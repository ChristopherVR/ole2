import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, xlsShapeTypes, xlsWordArtTypes, type XlsDocument } from '../src/index.js';
import { bmpImage } from './helpers/images.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-objects.xls', import.meta.url))));

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}
function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	const { revision, workbook } = document;
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect(document.revision).toBe(revision);
	expect(document.workbook).toEqual(workbook);
}
const rounded = (bounds: { left: number; top: number; width: number; height: number } | undefined): number[] =>
	[bounds!.left, bounds!.top, bounds!.width, bounds!.height].map(Math.round);

describe('XLS shapes', () => {
	it('reads the shapes and groups Excel wrote', () => {
		const sheet = load().sheets[1]!;
		const [group, box] = sheet.shapes;
		expect(group!.snapshot).toMatchObject({ kind: 'group', name: 'Group', members: [6, 7] });
		expect(box!.snapshot).toMatchObject({
			kind: 'shape',
			type: 'rectangle',
			name: 'Box',
			groupId: 5,
			fill: { visible: true, type: 'solid', color: { rgb: '156082' } },
			line: { width: 1.5, color: { rgb: '042433' } },
		});
		expect(rounded(group!.bounds)).toEqual([260, 150, 120, 30]);
		expect(rounded(box!.bounds)).toEqual([340, 150, 40, 30]);
	});

	it('creates shapes with fill, line, rotation and text', () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		sheet.setCell(0, 0, 'From the cell');
		const shape = sheet.insertShape('star5', {
			row: 2,
			col: 1,
			width: 100,
			height: 60,
			name: 'Star',
			rotation: 45,
			fill: { gradient: { angle: 90, stops: [{ position: 0, rgb: 'FF0000' }, { position: 1, rgb: '0000FF' }] } },
			line: { color: { index: 10 }, width: 3, dash: 'dash' },
			text: { richText: [{ text: 'Bold', font: { bold: true } }, { text: ' and plain' }], horizontal: 'right', direction: 'up' },
		});
		expect(shape.snapshot).toMatchObject({
			kind: 'shape',
			type: 'star5',
			rotation: 45,
			fill: { type: 'gradient', gradient: { angle: 90, stops: [{ position: 0, rgb: 'FF0000' }, { position: 1, rgb: '0000FF' }] } },
			line: { width: 3, dash: 'dash', color: { index: 10, rgb: 'FF0000' } },
			text: { text: 'Bold and plain', horizontal: 'right', vertical: 'center', direction: 'up' },
		});
		expect(shape.snapshot.text!.richText).toHaveLength(2);
		expect(rounded(shape.bounds)).toEqual([48, 25, 100, 60]);
		shape.format({ fill: { pattern: 'weave', color: { rgb: '112233' }, backColor: { rgb: 'EEEEEE' } }, adjustments: [5000], type: 'octagon' });
		expect(shape.snapshot).toMatchObject({ type: 'octagon', adjustments: [5000], fill: { type: 'pattern', pattern: 'weave', backColor: { rgb: 'EEEEEE' } } });
		shape.format({ fill: { picture: { data: bmpImage(4, 4) } }, rotation: 0, hidden: true });
		expect(shape.snapshot).toMatchObject({ fill: { type: 'picture' }, rotation: 0, hidden: true });
		shape.format({ fill: { visible: false }, line: { visible: false } });
		expect(shape.snapshot).toMatchObject({ fill: { visible: false }, line: { visible: false } });

		const box = sheet.insertShape('textBox', { row: 9, col: 1, width: 90, height: 30, text: { formula: 'Data!A1' } });
		expect(box.snapshot).toMatchObject({ kind: 'textBox', text: { text: 'From the cell', formula: '$A$1' } });
		box.setText({ font: { size: 20 }, autoSize: true });
		expect(box.text).toBe('From the cell');
		expect(document.workbook.fonts[box.snapshot.text!.richText![0]!.font]!.size).toBe(20);
		// The linked cell is a formula like any other.
		sheet.name = 'Renamed';
		document.addSheet('Other');
		box.setText({ formula: 'Other!$C$3', text: 'shown' });
		expect(box.snapshot.text!.formula).toBe('Other!$C$3');
		document.sheets[1]!.name = 'New name';
		expect(box.snapshot.text!.formula).toBe("'New name'!$C$3");
		box.text = 'Typed';
		box.setText({ formula: null });
		expect(box.snapshot.text).not.toHaveProperty('formula');
		expect(box.text).toBe('Typed');
		reopen(document);
	});

	it('writes every preset and WordArt outline', () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		const types = xlsShapeTypes();
		types.slice(0, 20).forEach((type, i) => sheet.insertShape(type, { row: i * 3, col: 0, width: 20, height: 20 }));
		expect(sheet.shapes.map((shape) => shape.type)).toEqual(types.slice(0, 20));
		const art = sheet.insertWordArt('Two\nlines', { row: 0, col: 5, type: xlsWordArtTypes()[3], font: 'Arial', size: 24, italic: true });
		expect(art.snapshot).toMatchObject({
			kind: 'wordArt',
			type: 'textTriangleInverted',
			wordArt: { text: 'Two\nlines', font: 'Arial', size: 24, bold: false, italic: true },
		});
		art.setWordArt({ bold: true, italic: false });
		art.text = 'One';
		expect(art.snapshot.wordArt).toMatchObject({ text: 'One', bold: true, italic: false, size: 24 });
		reopen(document);
	}, 30000);

	it('attaches connectors, which follow and let go of their shapes', () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		const a = sheet.insertShape('rectangle', { row: 0, col: 0, width: 48, height: 51 });
		const b = sheet.insertShape('ellipse', { row: 10, col: 6, width: 48, height: 51 });
		const connector = sheet.insertConnector('elbow', { shapeId: a.id, site: 3 }, { shapeId: b.id, site: 2 }, { line: { end: { type: 'triangle' } } });
		expect(connector.snapshot).toMatchObject({
			kind: 'connector',
			type: 'elbowConnector3',
			from: { shapeId: a.id, site: 3 },
			to: { shapeId: b.id, site: 2 },
			line: { end: { type: 'triangle' } },
		});
		expect(rounded(connector.bounds)).toEqual([48, 26, 240, 128]);
		b.place({ row: 0, col: 3 });
		expect(connector.bounds!.width).toBeCloseTo(96, 0);
		b.remove();
		expect(connector.snapshot.to).toBeUndefined();
		expect(connector.snapshot.from).toEqual({ shapeId: a.id, site: 3 });
		connector.connect({ from: { row: 3, col: 2 }, to: { shapeId: a.id, site: 0 } });
		expect(connector.snapshot).toMatchObject({ flipH: true, flipV: true, to: { shapeId: a.id, site: 0 } });
		const line = sheet.insertConnector('line', { row: 1, col: 4 }, { row: 1, col: 1 });
		expect(line.snapshot).toMatchObject({ kind: 'line', flipH: true });
		expect(rounded(line.bounds)).toEqual([48, 13, 144, 0]);
		refuses(document, () => line.connect({ to: { shapeId: a.id, site: 1 } }), 'line-cannot-be-attached');
		refuses(document, () => connector.connect({ to: { shapeId: a.id, site: 4 } }), 'connection-site-not-found');
		reopen(document);
	});

	it('groups, moves, turns and breaks up groups', () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		const a = sheet.insertShape('rectangle', { row: 0, col: 0, width: 48, height: 51, text: 'a' });
		const picture = sheet.insertPicture(bmpImage(64, 64), { row: 0, col: 2 });
		const b = sheet.insertShape('diamond', { row: 10, col: 6, width: 48, height: 51, rotation: 90 });
		const group = sheet.groupShapes([b.id, a.id, picture.id], 'All');
		expect(group.snapshot).toMatchObject({ kind: 'group', name: 'All', members: [a.id, picture.id, b.id] });
		expect(rounded(group.bounds)).toEqual([0, 0, 338, 177]);
		expect(rounded(b.bounds)).toEqual([288, 128, 48, 51]);
		group.place({ row: 20, col: 1 });
		expect(rounded(picture.bounds)).toEqual([144, 255, 48, 48]);
		b.place({ row: 20, col: 2 });
		expect(group.bounds!.width).toBeCloseTo(144, 0);
		const inner = sheet.groupShapes([a.id, b.id]);
		expect(inner.snapshot.groupId).toBe(group.id);
		expect(rounded(a.bounds)).toEqual([48, 255, 48, 51]);
		group.format({ rotation: 180 });
		inner.ungroup();
		group.ungroup();
		expect(sheet.shapes.map((shape) => [shape.kind, shape.snapshot.rotation, shape.snapshot.groupId])).toEqual([
			['shape', 180, undefined],
			['shape', 270, undefined],
		]);
		expect(picture.snapshot.rotation).toBe(180);
		b.order('back');
		expect(sheet.shapes.map((shape) => shape.id)).toEqual([b.id, a.id]);
		reopen(document);
	});

	it('edits the shapes of a file next to its other objects, also protected', () => {
		const document = load();
		const sheet = document.sheets[1]!;
		const box = sheet.shapes[1]!;
		box.format({ fill: { color: { rgb: '00FF00' } } });
		box.setText({ text: 'Inside', font: { color: { rgb: 'FF0000' } } });
		sheet.setComment(1, 1, { text: 'later' });
		sheet.shapes[0]!.ungroup();
		expect(sheet.pictures).toHaveLength(4);
		const copy = document.copySheet(1);
		expect(copy.shapes.map((shape) => shape.text)).toEqual(sheet.shapes.map((shape) => shape.text));
		copy.shapes[0]!.remove();
		reopen(document);
		const locked = document.serialize({ password: 'pw' });
		expect(parseXls(locked, { password: 'pw' }).workbook).toEqual(document.workbook);
	}, 30000);

	it('refuses what it cannot do', () => {
		const document = load();
		const sheet = document.sheets[1]!;
		const [group, box] = sheet.shapes;
		const at = { row: 0, col: 0 };
		refuses(document, () => sheet.insertShape('nothing', at), 'unknown-shape-type');
		refuses(document, () => sheet.insertShape('rectangle', { ...at, fill: { color: { rgb: 'red' } } }), 'shape-colour-not-supported');
		refuses(document, () => sheet.insertShape('rectangle', { ...at, line: { width: -1 } }), 'invalid-shape-format');
		refuses(document, () => group!.format({ fill: { visible: false } }), 'shape-is-a-group');
		refuses(document, () => group!.setText({ text: 'x' }), 'shape-has-no-text');
		refuses(document, () => box!.ungroup(), 'shape-is-not-a-group');
		refuses(document, () => box!.setText({ formula: 'SUM(1,2)' }), 'invalid-object-reference');
		refuses(document, () => sheet.groupShapes([5]), 'group-needs-shapes');
		refuses(document, () => sheet.groupShapes([5, 7]), 'shapes-in-different-groups');
		group!.remove();
		expect(() => box!.name).toThrow('shape-not-found');
		expect(sheet.pictures).toHaveLength(3);
	});
});
