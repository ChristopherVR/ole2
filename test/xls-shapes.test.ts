import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, xlsShapeTypes, xlsWordArtTypes, type XlsDocument, type XlsPathStep } from '../src/index.js';
import type { ArtNode } from '../src/legacy-excel-drawing.js';
import { readShapePath } from '../src/legacy-excel-shape-path.js';
import { setComplexProp, setProps } from '../src/ppt/edit/shape-props.js';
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

	it('keeps loose connectors and knows the sites of the presets', { timeout: 30_000 }, () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		const loose = sheet.insertConnector('straight', { row: 1, col: 1 }, { row: 4, col: 4 });
		// Without a rule in the drawing Excel takes it for a plain shape.
		const rules = (): number => Buffer.from(document.getStream('Workbook')!).toString('latin1').split('\x12\xf0\x18\0\0\0').length - 1;
		expect(rules()).toBe(1);
		const callout = sheet.insertShape('borderCallout1', { row: 5, col: 0, width: 96, height: 51 });
		const [first, ...sites] = callout.connectionSites!;
		expect(first).toBeUndefined();
		expect(sites.map((site) => [Math.round(site!.x), Math.round(site!.y)])).toEqual([[48, 64], [48, 115], [0, 89], [96, 89]]);
		loose.connect({ from: { shapeId: callout.id, site: 4 } });
		expect(rounded(loose.bounds)[0]).toBe(96);
		refuses(document, () => loose.connect({ to: { shapeId: callout.id, site: 0 } }), 'connection-site-not-found');
		loose.connect({ from: { row: 1, col: 1 } });
		expect(rules()).toBe(1);
		const known = xlsShapeTypes().filter((type) => sheet.insertShape(type, { row: 9, col: 9 }).connectionSites);
		expect(known).toEqual(xlsShapeTypes());
		// Moved handles move the sites with them; Excel 16 puts connectors at the same places.
		const arrow = sheet.insertShape('rightArrow', { row: 9, col: 1, width: 100, height: 60, adjustments: [10000, 2000] });
		const at = arrow.connectionSites!.map((site) => [Math.round(site!.x - arrow.bounds!.left), Math.round(site!.y - arrow.bounds!.top)]);
		expect(at).toEqual([[46, 0], [0, 30], [46, 60], [100, 30]]);
		loose.connect({ to: { shapeId: arrow.id, site: 0 } });
		arrow.format({ adjustments: [15000] });
		expect(Math.abs(loose.bounds!.left + loose.bounds!.width - arrow.connectionSites![0]!.x)).toBeLessThan(0.1);
		const word = sheet.insertWordArt('Word', { row: 20, col: 1 });
		expect(word.connectionSites).toHaveLength(4);
		loose.connect({ to: { shapeId: word.id, site: 2 } });
		const free = sheet.insertFreeform({ steps: [{ move: [0, 0] }, { line: [80, 0] }, { curve: [100, 10, 100, 50, 80, 60] }, { line: [0, 0] }, { close: true }] }, { row: 25, col: 1 });
		// One site for every end, and none again for the return to the start.
		expect(free.connectionSites).toHaveLength(3);
		loose.connect({ to: { shapeId: free.id, site: 1 } });
		refuses(document, () => loose.connect({ to: { shapeId: free.id, site: 3 } }), 'connection-site-not-found');
		const pair = sheet.groupShapes([word.id, free.id]);
		expect(pair.connectionSites).toBeUndefined();
		refuses(document, () => loose.connect({ to: { shapeId: pair.id, site: 0 } }), 'group-has-no-connection-sites');
		loose.remove();
		expect(rules()).toBe(0);
	});

	it('draws freeforms and gives them other outlines', () => {
		const document = createXls({ sheets: ['Data'] });
		const sheet = document.sheets[0]!;
		const steps: XlsPathStep[] = [{ move: [0, 0] }, { line: [100, 0] }, { curve: [140, 10, 140, 70, 100, 80] }, { line: [0, 80.5] }, { close: true }];
		const shape = sheet.insertFreeform({ steps }, { row: 2, col: 1, text: 'Hi', fill: { color: { rgb: 'FFCC00' } } });
		expect(shape.snapshot).toMatchObject({ kind: 'freeform', path: { width: 140, height: 80.5, steps }, text: { text: 'Hi' }, fill: { visible: true } });
		expect(rounded(shape.bounds)).toEqual([48, 26, 140, 80]);
		const open = sheet.insertFreeform({ width: 10, height: 10, steps: [{ move: [0, 0] }, { line: [5, 10] }, { line: [10, 0] }] }, { row: 2, col: 5, width: 90, height: 30 });
		expect(open.snapshot.fill!.visible).toBe(false);
		expect(rounded(open.bounds)).toEqual([240, 26, 90, 30]);
		open.setPath({ steps: [{ move: [0, 0] }, { line: [7, 0] }] });
		expect(open.snapshot.path).toEqual({ width: 7, height: 1, steps: [{ move: [0, 0] }, { line: [7, 0] }] });
		expect(rounded(open.bounds)).toEqual([240, 26, 90, 30]);
		const bad: unknown[] = [
			[], [{ move: [0, 0] }], [{ line: [0, 0] }, { line: [1, 1] }], [{ move: [0, 0] }, { close: true }],
			[{ move: [0, 0] }, { move: [1, 1] }, { line: [2, 2] }], [{ move: [0, 0] }, { line: [1, NaN] }],
			[{ move: [0, 0] }, { line: [1, 1] }, { close: true }, { line: [2, 2] }], [{ move: [0, 0] }, { line: [1, 1], close: true }],
			[{ move: [0, 0] }, { curve: [1, 1] }], [{ move: [0, 0] }, null], [{ move: [0, 0] }, { line: [1, 1] }, { move: [3, 3] }],
		];
		for (const list of bad) refuses(document, () => open.setPath({ steps: list as XlsPathStep[] }), 'invalid-shape-path');
		const box = sheet.insertShape('rectangle', { row: 0, col: 0 });
		refuses(document, () => box.setPath({ steps }), 'shape-is-not-a-freeform');
		document.copySheet(0);
		const locked = parseXls(document.serialize({ password: 'pw' }), { password: 'pw' });
		expect(locked.sheets[1]!.shapes[0]!.snapshot.path).toEqual({ width: 140, height: 80.5, steps });
		reopen(document);
	});

	it('reads outlines Excel wrote, and none it cannot state', () => {
		const node = (vertices: string, segments: string, simple: [number, number][] = []): ArtNode => {
			const out: ArtNode = { type: 0xf004, version: 15, instance: 0, children: [] };
			setProps(out, new Map(simple));
			setComplexProp(out, 325, Uint8Array.from(Buffer.from(vertices, 'hex')));
			if (segments) setComplexProp(out, 326, Uint8Array.from(Buffer.from(segments, 'hex')));
			return out;
		};
		// A shape drawn with BuildFreeform in Excel 16: two lines.
		const excel = '030003000800000000000000000078b0090060c00700f060130000000000';
		const size: [number, number][] = [[322, 0x1360f1], [323, 0x7c061]];
		const lines = [{ move: [0, 0] }, { line: [50, 40] }, { line: [100, 0] }];
		expect(readShapePath(node(excel, '0400040002000040010001000080', size))?.steps).toEqual(lines);
		// The same with the editing hints other writers add, or with no segments but a kind of path.
		expect(readShapePath(node(excel, '050005000200004000ac010001000080', size))?.steps).toEqual(lines);
		expect(readShapePath(node(excel, '', [...size, [324, 0]]))?.steps).toEqual(lines);
		expect(readShapePath(node(excel, '', size))?.steps).toEqual([...lines, { close: true }]);
		// Points of two bytes a coordinate.
		expect(readShapePath(node('03000200f0ff0000000060545454', '', [[324, 0]]))).toBeUndefined();
		expect(readShapePath(node('02000200f0ff0000000060545454', '', [[324, 0]]))?.steps).toHaveLength(2);
		// An arc, more segments than points, and a coordinate from a formula.
		expect(readShapePath(node(excel, '010001000200' + '04a3', size))).toBeUndefined();
		expect(readShapePath(node(excel, '020002000200' + '0040' + 'ff1f', size))).toBeUndefined();
		expect(readShapePath(node(excel.replace('080000000000', '080000000080'), '0400040002000040010001000080', size))).toBeUndefined();
	});

	it('states arcs as curves', () => {
		const node: ArtNode = { type: 0xf004, version: 15, instance: 0, children: [{ type: 0xf00a, version: 2, instance: 0, data: new Uint8Array(8) }] };
		const bytes = (hex: string): Uint8Array => Uint8Array.from(Buffer.from(hex, 'hex'));
		setProps(node, new Map([[322, 1270000], [323, 1270000], [324, 4]]));
		// An ellipse around the middle: centre, radii, and angles of 0 and 360 degrees.
		const points = [635000, 635000, 635000, 635000, 0, 360 * 65536].map((value) => {
			const out = Buffer.alloc(4);
			out.writeInt32LE(value);
			return out.toString('hex');
		});
		setComplexProp(node, 325, bytes('030003000800' + points.join('')));
		setComplexProp(node, 326, bytes('030003000200' + '03a2' + '0160' + '0080'));
		const path = readShapePath(node)!;
		expect(path).toMatchObject({ width: 100, height: 100 });
		expect(path.steps.filter((step) => 'curve' in step).length).toBeGreaterThan(1);
		const [first] = path.steps;
		expect((first as { move: number[] }).move.map(Math.round)).toEqual([100, 50]);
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
