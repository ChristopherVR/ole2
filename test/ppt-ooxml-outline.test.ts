import { describe, expect, it } from 'vitest';
import { PptDocument, type PptShape } from '../src/ppt-document.js';
import { presetName, presetType } from '../src/ppt/edit/shape-presets.js';
import { binaryPreset, ooxmlPreset } from '../src/ppt/ooxml/preset-map.js';
import { ZipPackage } from '../src/ppt/ooxml/zip.js';
import { expectRefusal, fixture } from './ppt-editing-helpers.js';

const DECK = fixture('ppt/ooxml-copies.ppt');
const deck = (policy: 'refuse' | 'update' | 'discard' = 'update'): PptDocument => new PptDocument(DECK, { ooxmlMirror: policy });
const find = (document: PptDocument, name: string): PptShape => document.slides.flatMap((slide) => slide.shapes).find((shape) => shape.name === name)!;
const xml = (shape: PptShape): string => new TextDecoder().decode(new ZipPackage(shape.ooxmlCopy!.data).read(shape.ooxmlCopy!.part!));
const again = (document: PptDocument): PptDocument => new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
const [RED, BLUE] = [{ rgb: 'FF0000' }, { rgb: '0000FF' }];
const stops = [{ position: 0, color: RED }, { position: 1, color: BLUE }];
/** What PowerPoint 16 stored for the shapes of a PPTX file: [binary type, width, height, adjustments, preset, OOXML adjustments]. */
const PAIRS = JSON.parse(new TextDecoder().decode(fixture('ppt/preset-adjustments.json'))) as Array<[number, number, number, (number | null)[], string, Record<string, number>]>;

describe('presets of both formats', () => {
	it('match what PowerPoint makes of them', () => {
		for (const [type, width, height, stored, preset, values] of PAIRS) {
			const made = ooxmlPreset(type, stored.map((value) => value ?? undefined), width, height)!;
			expect(made.name, String(type)).toBe(preset);
			// One stored step is 4.6 OOXML units, more along the longer side.
			const step = (5 * Math.max(width, height)) / Math.min(width, height);
			for (const { name, value, fixed } of made.adjustments) if (!fixed) expect(Math.abs(value - values[name]!), `${type} ${name}`).toBeLessThan(2.4 * step);
			const back = binaryPreset(preset, new Map(Object.entries(values)), width, height)!;
			expect(presetName(type)).toBe(back.type);
			// PowerPoint states some defaults of curved connectors that this package leaves out.
			stored.forEach((value, i) => value !== null && !preset.startsWith('curvedConnector') && expect(Math.abs((back.adjustments[i] ?? NaN) - value), `${type} ${i}`).toBeLessThan(1.1));
		}
	});
	it('have no OOXML form for types that PowerPoint turns into freeforms', () => {
		for (const name of ['trapezoid', 'donut', 'bentUpArrow', 'heart']) expect(ooxmlPreset(presetType(name)!, [], 100, 100), name).toBeUndefined();
		expect(binaryPreset('teardrop', new Map(), 100, 100)).toBeUndefined();
	});
});

describe('outline of shapes with a copy', () => {
	it('takes adjustments, another preset and an outline of its own', () => {
		const document = deck();
		find(document, 'Gradient').setPresetType('rightArrow', [14400, 5400]);
		const { width, height } = find(document, 'Gradient').bounds!;
		let saved = find(again(document), 'Gradient');
		expect([saved.presetType, saved.adjustments]).toEqual(['rightArrow', [14400, 5400]]);
		expect(xml(saved)).toContain(`<a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val ${Math.round((100000 / 3) * (width / height))}"/>`);
		find(document, 'Gradient').setPath([{ type: 'move', x: 0, y: 0 }, { type: 'line', x: 100, y: 0 }, { type: 'curve', x1: 100, y1: 50, x2: 50, y2: 100, x: 0, y: 100 }, { type: 'close' }]);
		saved = find(again(document), 'Gradient');
		expect(xml(saved)).toMatch(/<a:custGeom.*<a:path w="158750" h="158750"><a:moveTo><a:pt x="0" y="0"\/><\/a:moveTo><a:lnTo>.*<a:cubicBezTo>.*<a:close\/><\/a:path>/s);
		expect(xml(saved)).not.toContain('prstGeom');
	});
	it('keeps the proportions that OOXML states when a shape grows', () => {
		const document = deck();
		find(document, 'Plain member').setPresetType('chevron');
		const before = /fmla="val (\d+)"/.exec(xml(find(document, 'Plain member')))![1]!;
		find(document, 'Plain member').width *= 2;
		const saved = find(again(document), 'Plain member');
		expect(xml(saved)).toContain(`fmla="val ${before}"`);
		expect(saved.adjustments[0]).toBeCloseTo(21600 - (21600 - 16200) / 2, -1);
	});
	it('is read from and written to the copy where the records hold a picture', () => {
		const document = deck();
		find(document, 'Glow').setPresetType('hexagon');
		find(document, 'Glow').setAdjustments([9000]);
		const saved = find(again(document), 'Glow');
		expect(saved.adjustments).toEqual([9000]);
		expect(xml(saved)).toMatch(/prst="hexagon"><a:avLst><a:gd name="adj" fmla="val \d+"\/><a:gd name="vf" fmla="val 115470"\/>/);
		expect(xml(saved)).toContain('<a:glow');
	});
	it('refuses what has no counterpart', () => {
		const document = deck();
		expectRefusal(document, () => find(document, 'Gradient').setPresetType('donut'), /no outline like that/);
		expectRefusal(document, () => find(document, 'Line').setPresetType('ellipse'), /connector/);
		expectRefusal(document, () => find(document, 'Table').setPresetType('ellipse'), /./);
		expectRefusal(document, () => find(document, 'Gradient').setPresetType('nothing'), /Unknown preset/);
		expectRefusal(document, () => find(document, 'Star').setAdjustments([1.5]), /32-bit integers/);
	});
	it('changes the preset of shapes without a copy', () => {
		const document = new PptDocument(fixture('ppt/editing.ppt'), { ooxmlMirror: 'discard' });
		const shape = document.slides[0]!.addShape({ type: 'ellipse', name: 'New', text: 'Text', bounds: { x: 10, y: 10, width: 400, height: 200 } });
		shape.setPresetType('roundedRectangle', [2000]);
		const saved = find(new PptDocument(document.getBytes()), 'New');
		expect([saved.presetType, saved.adjustments, saved.text]).toEqual(['roundedRectangle', [2000], 'Text']);
	});
});

describe('patterns and round gradients', () => {
	const added = (document: PptDocument, name: string): PptShape => document.slides[0]!.addShape({ type: 'ellipse', name, text: 'A\rB', bounds: { x: 10, y: 10, width: 400, height: 200 } });
	it('fades both colours of a pattern', () => {
		for (const name of ['Glow', 'Gradient']) {
			const document = deck();
			find(document, name).setFill({ pattern: 'trellis', color: RED, backColor: BLUE, opacity: 0.5 });
			let saved = find(again(document), name);
			expect(xml(saved)).toMatch(/<a:fgClr><a:srgbClr val="FF0000"><a:alpha val="50000"\/><\/a:srgbClr><\/a:fgClr><a:bgClr><a:srgbClr val="0000FF"><a:alpha val="50000"\/>/);
			expect(saved.fill).toMatchObject({ type: 'pattern', pattern: 'trellis', opacity: 0.5 });
			find(document, name).setFill({ opacity: 0.25 });
			saved = find(again(document), name);
			expect(xml(saved).match(/<a:alpha val="25000"\/>/g)).toHaveLength(2);
			find(document, name).setFill({ opacity: 1 });
			expect(xml(find(again(document), name))).not.toMatch(/<a:pattFill.*a:alpha.*<\/a:pattFill>/s);
		}
	});
	it('get a copy of their own, which PowerPoint needs to name them', () => {
		const document = deck();
		added(document, 'New').setFill({ pattern: 'wave', color: RED, backColor: BLUE });
		const saved = find(again(document), 'New');
		expect(saved.ooxmlCopy!.kind).toBe('shape');
		expect(xml(saved)).toMatch(/prst="ellipse".*<a:pattFill[^>]*prst="wave".*<a:ln .*<a:t>A<\/a:t>.*<a:t>B<\/a:t>/s);
		// A shadow is beyond the copy; the pattern still looks right without one.
		const plain = deck('discard');
		added(plain, 'New').setFill({ pattern: 'wave', color: RED, backColor: BLUE });
		expect(find(plain, 'New').mirrored).toBe(false);
	});
	it('hold a round gradient through later edits', () => {
		const document = deck();
		added(document, 'New').setFill({ gradient: { shape: 'circle', center: { x: 0.5, y: 0.5 }, stops } });
		find(document, 'New').setLine({ widthPoints: 4 });
		find(document, 'New').setFill({ opacity: 0.5 });
		find(document, 'New').rotation = 30;
		const saved = find(again(document), 'New');
		expect(saved.fill.gradient).toMatchObject({ shape: 'circle', center: { x: 0.5, y: 0.5 } });
		expect(xml(saved)).toMatch(/<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"\/>/);
		expect(xml(saved)).toMatch(/rot="1800000".*w="50800"/s);
		// Without the copy it is what PowerPoint itself stores: a rectangular gradient.
		expect(find(new PptDocument(document.getBytes()), 'New').fill.gradient!.shape).toBe('rectangular');
		find(document, 'New').setFill({ gradient: { shape: 'rectangular', center: { x: 0.5, y: 0.5 }, stops } });
		expect(xml(find(again(document), 'New'))).toContain('path="rect"');
	});
	it('refuse a round gradient that nothing can hold', () => {
		for (const policy of ['refuse', 'discard'] as const) {
			const document = deck(policy);
			added(document, 'New');
			expectRefusal(document, () => find(document, 'New').setFill({ gradient: { shape: 'circle', stops } }), /ooxmlMirror: 'update'/);
		}
		const document = deck();
		expectRefusal(document, () => find(document, 'Text Placeholder 2').setFill({ gradient: { shape: 'circle', stops } }), /placeholder/);
		expect(() => find(document, 'Text Placeholder 2').setFill({ pattern: 'wave' })).not.toThrow();
		find(document, 'Glow').setFill({ gradient: { shape: 'circle', stops } });
		expect(find(again(document), 'Glow').fill.gradient!.shape).toBe('circle');
	});
});
