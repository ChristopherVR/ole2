import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt, pptPresetShapes, pptWordArtStyles, type PptPathCommand, type PptPresetShape, type PptWordArtOptions } from '../src/index.js';
import { editing, expectRefusal, fixture, reopen } from './ppt-editing-helpers.js';

const box = { x: 400, y: 800, width: 1600, height: 800 };
const heart: PptPathCommand[] = [
	{ type: 'move', x: 1000, y: 700 },
	{ type: 'curve', x1: 1200, y1: 300, x2: 1700, y2: 600, x: 1000, y: 1300 },
	{ type: 'curve', x1: 300, y1: 600, x2: 800, y2: 300, x: 1000, y: 700 },
	{ type: 'close' },
];
const corner: PptPathCommand[] = [{ type: 'move', x: 100, y: 200 }, { type: 'line', x: 900, y: 200 }, { type: 'line', x: 900, y: 600 }];

describe('PPT freeforms', () => {
	it('reads outlines drawn in PowerPoint', () => {
		const shapes = parsePpt(new Uint8Array(readFileSync(new URL('./fixtures/ppt/freeforms.ppt', import.meta.url)))).slides[0]!.shapes;
		const [closed, open, curve] = shapes.map((shape) => shape.path!);
		expect(closed!.map((command) => command.type)).toEqual(['move', 'line', 'curve', 'line', 'line', 'close']);
		expect(closed![0]).toMatchObject({ type: 'move', x: 480, y: 480 });
		const curved = closed![2]!;
		expect('x' in curved && [curved.x, curved.y].map(Math.round)).toEqual([1280, 1280]);
		expect(open!.map((command) => command.type)).toEqual(['move', 'line', 'curve', 'curve']);
		expect(curve!.map((command) => command.type)).toEqual(['move', 'curve']);
		expect([shapes[0]!.connectionSites, shapes[1]!.connectionSites?.length, shapes[1]!.connectionSites?.[0]]).toEqual([undefined, 4, { x: 2400, y: 480 }]);
	});
	it('creates shapes and changes their points', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const shape = slide.addFreeform({ path: heart, name: 'Heart', fill: { type: 'solid', color: { rgb: 'CC0033' } } });
		const line = slide.addFreeform({ path: corner });
		expect([line.bounds, line.fill.visible]).toEqual([{ x: 100, y: 200, width: 800, height: 400 }, false]);
		expect(shape.path!.map((command) => ('x' in command ? { ...command, x: Math.round(command.x), y: Math.round(command.y) } : command))[0]).toEqual(heart[0]);
		expect(line.connectionSites).toEqual([{ x: 100, y: 200 }, { x: 900, y: 200 }, { x: 900, y: 600 }]);
		// The frame holds the curves, not their control points.
		expect(shape.bounds!.x).toBeGreaterThan(600);
		expect(shape.bounds!.y).toBeGreaterThan(450);
		shape.setPath(corner);
		shape.width = 1600;
		const saved = reopen(document).slides[0]!.shapes[0]!;
		expect([saved.presetType, saved.name, saved.path]).toEqual(['freeform', 'Heart', [corner[0], { type: 'line', x: 1700, y: 200 }, { type: 'line', x: 1700, y: 600 }]]);
	});
	it('keeps points of turned shapes and turns presets into freeforms', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const shape = slide.addShape({ type: 'triangle', bounds: box, adjustments: [3000] });
		expect(shape.path).toBeUndefined();
		shape.rotation = 90;
		shape.setPath(corner);
		expect([shape.path, shape.absoluteBounds, shape.rotation, shape.adjustments]).toEqual([corner, { x: 100, y: 200, width: 800, height: 400 }, 90, []]);
		expect(reopen(document).slides[0]!.shapes[0]!.path).toEqual(corner);
	});
	it('refuses unusable outlines atomically', () => {
		const document = editing();
		const slide = document.addSlide();
		const free = slide.addFreeform({ path: corner });
		const text = slide.addTextBox({ bounds: box, text: 'x' });
		for (const [path, reason] of [
			[[], /at least two/],
			[[corner[0]!, corner[0]!], /line or a curve/],
			[[corner[1]!, corner[0]!], /starts with a move/],
			[[corner[0]!, { type: 'line', x: NaN, y: 1 }], /must be numbers/],
			[[corner[0]!, { type: 'spiral' } as never], /move, line, curve, arc and close/],
			[[corner[0]!, { type: 'arc' } as never], /An arc needs/],
		] as const) {
			expectRefusal(document, () => slide.addFreeform({ path }), reason);
			expectRefusal(document, () => free.setPath(path), reason);
		}
		expectRefusal(document, () => text.setPath(corner), /Only freeforms/);
	});
});

describe('PPT WordArt', () => {
	it('creates and edits every style', () => {
		const document = createPpt();
		const slide = document.addSlide();
		for (const style of pptWordArtStyles()) slide.addWordArt({ text: 'Résumé\nTwo', style, bounds: box, fontName: 'Impact', bold: true });
		const shapes = reopen(document).slides[0]!.shapes;
		expect(shapes.map((shape) => shape.wordArt!.style)).toEqual(pptWordArtStyles());
		expect(shapes[0]!.wordArt).toEqual({ text: 'Résumé\rTwo', style: 'plain', fontName: 'Impact', fontSize: 36, bold: true, italic: false, alignment: 'center', spacing: 1 });
		const shape = slide.shapes[0]!;
		shape.setWordArt({ text: 'Final', style: 'wave1', bold: false, italic: true, alignment: 'stretch', spacing: 1.5, fontSize: 40 });
		expect(reopen(document).slides[0]!.shapes[0]!.wordArt).toEqual({ text: 'Final', style: 'wave1', fontName: 'Impact', fontSize: 40, bold: false, italic: true, alignment: 'stretch', spacing: 1.5 });
	});
	it('refuses invalid WordArt atomically', () => {
		const document = editing();
		const slide = document.addSlide();
		const refuse = (change: Partial<PptWordArtOptions>, reason: RegExp) => expectRefusal(document, () => slide.addWordArt({ text: 'a', bounds: box, ...change }), reason);
		refuse({ text: '' }, /needs text/);
		refuse({ style: 'square' }, /style/);
		refuse({ fontSize: 0 }, /font size/);
		refuse({ spacing: 9 }, /spacing/);
		refuse({ alignment: 'middle' as never }, /alignment/);
		refuse({ fontName: '' }, /Font names/);
		const plain = slide.addShape({ type: 'rectangle', bounds: box });
		expect(plain.wordArt).toBeUndefined();
		expectRefusal(document, () => plain.setWordArt({ text: 'b' }), /not WordArt/);
	});
});

describe('PPT connection sites', () => {
	it('knows the sites of every preset shape', () => {
		const slide = createPpt().addSlide();
		for (const type of pptPresetShapes().filter((name) => !/onnector\d?$/.test(name) || name === 'flowchartConnector'))
			expect(slide.addShape({ type, bounds: box }).connectionSites?.length, type).toBeGreaterThanOrEqual(3);
	}, 30_000);
	it('follows adjustments, size, turning and flipping', () => {
		const slide = createPpt().addSlide();
		const at = (type: string, adjustments: (number | undefined)[] = []) => slide.addShape({ type, bounds: box, adjustments });
		const triangle = at('triangle', [5400]);
		expect(triangle.connectionSites![0]).toEqual({ x: 800, y: 800 });
		triangle.flipHorizontal = true;
		expect(triangle.connectionSites![0]).toEqual({ x: 1600, y: 800 });
		triangle.rotation = 180;
		expect(triangle.connectionSites![0]).toEqual({ x: 800, y: 1600 });
		// A bevel is as wide as it is high, whatever the shape of the frame.
		expect(at('bevel').connectionSites!.slice(1, 4)).toEqual([{ x: 1900, y: 1200 }, { x: 1200, y: 1600 }, { x: 1200, y: 1500 }]);
		expect(at('chevron', [10800]).connectionSites).toEqual([{ x: 800, y: 800 }, { x: 1200, y: 1200 }, { x: 800, y: 1600 }, { x: 2000, y: 1200 }]);
	});
	it('attaches connectors to them', () => {
		const document = editing();
		const slide = document.addSlide();
		const star = slide.addShape({ type: 'star5', bounds: box });
		const link = slide.addConnector({ from: { shapeId: star.shapeId, site: 2 }, to: { x: 3000, y: 2400 } });
		expect(link.absoluteBounds).toEqual({ x: 706, y: 1600, width: 2294, height: 800 });
		const arc = slide.addShape({ type: 'blockArc', bounds: box, adjustments: [90 * 65536] });
		expect(slide.addConnector({ from: { shapeId: arc.shapeId, site: 0 }, to: { x: 0, y: 0 } }).absoluteBounds).toEqual({ x: 0, y: 0, width: 1200, height: 1600 });
		expectRefusal(document, () => slide.addConnector({ from: { shapeId: arc.shapeId, site: 4 }, to: { x: 0, y: 0 } }), /no such connection site/);
	});
	it('puts them where PowerPoint 16 has them on adjusted shapes', () => {
		type Case = [type: PptPresetShape, adjustments: (number | null)[], width: number, height: number, sites: [number, number][]];
		const cases = JSON.parse(new TextDecoder().decode(fixture('ppt/connection-sites.json'))) as Case[];
		expect(cases.length).toBeGreaterThan(200);
		const slides = createPpt();
		let slide = slides.addSlide();
		cases.forEach(([type, adjustments, width, height, sites], index) => {
			if (index % 40 === 39) slide = slides.addSlide();
			const shape = slide.addShape({ type, bounds: { x: 0, y: 0, width, height }, adjustments: adjustments.map((value) => value ?? undefined) });
			const off = shape.connectionSites!.map(({ x, y }, i) => Math.max(Math.abs(x - sites[i]![0] * width), Math.abs(y - sites[i]![1] * height)));
			expect([shape.connectionSites!.length, Math.max(...off) < 1.5], `${type} ${adjustments}`).toEqual([sites.length, true]);
		});
	}, 60_000);
});
