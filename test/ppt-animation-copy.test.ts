import { readFileSync } from 'node:fs';
import { gunzipSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { PPT10, readTag } from '../src/ppt/edit/prog-tags.js';
import { setVariant } from '../src/ppt/edit/time-nodes.js';
import { liveTiming, timingChecksum } from '../src/ppt/ooxml/timing-copy.js';
import { loadedForm, TimingWriter } from '../src/ppt/ooxml/timing-xml.js';
import { writeXml } from '../src/ppt/ooxml/xml.js';
import { PptDocument, pptAnimationEffects, type PptDocumentOptions, type PptShape, type PptSlide } from '../src/ppt-document.js';

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/ppt/${name}`, import.meta.url)));
const open = (options: PptDocumentOptions = { ooxmlMirror: 'update' }): { document: PptDocument; slide: PptSlide; shape: (name: string) => PptShape } => {
	const document = new PptDocument(fixture('animation-copy.ppt'), options);
	const slide = document.slides[0]!;
	return { document, slide, shape: (name) => slide.shapes.find((item) => item.name === name)! };
};
const list = (document: PptDocument, slide = 0): string[] => {
	const { animations, shapes } = document.slides[slide]!;
	return animations.map((item) => `${shapes.find((shape) => shape.shapeId === item.shapeId)?.name}${item.part ? '*' : ''} ${item.effect} ${item.trigger}`);
};
const again = (document: PptDocument): PptDocument => new PptDocument(document.getBytes(), { ooxmlMirror: 'update' });
const sheet = (document: PptDocument, slide = 0) => new PptPackage(document.getBytes()).object(document.slides[slide]!.persistId);
const timing = (document: PptDocument, slide = 0): string => {
	const copy = liveTiming(sheet(document, slide));
	return copy ? writeXml(copy.xml) : '';
};

describe('the XML of a time tree', () => {
	const expected = JSON.parse(gunzipSync(fixture('animation-timings.json.gz')).toString()) as Record<string, string>;
	const xmlOf = (document: PptDocument): string => {
		const records = readTag(sheet(document), PPT10)!;
		const tree = records.find((node) => node.type === 0xf144)!;
		loadedForm(tree, (node, kind) => setVariant(node, 20, kind));
		// PowerPoint sorts the list of builds by shape when it saves.
		const builds = [...records.find((node) => node.type === 0x2b02)!.children!].sort((a, b) => new DataView(a.children![0]!.data!.slice().buffer).getUint32(8, true) - new DataView(b.children![0]!.data!.slice().buffer).getUint32(8, true));
		const writer = new TimingWriter({ shape: (id) => id - 3072, paragraphs: (_id, start) => (start ? [1, 1] : [0, 0]) });
		return writeXml({ before: '', root: writer.write(tree, builds), after: '' });
	};
	it.each(['entrance', 'exit', 'emphasis', 'motionPath'] as const)('is what PowerPoint writes for every %s effect', (effectClass) => {
		const { document, slide, shape } = open({ ooxmlMirror: 'discard' });
		slide.clearAnimations();
		for (const effect of pptAnimationEffects[effectClass]) {
			const base = { effect, effectClass };
			const add = (more: object): boolean => {
				try {
					slide.addAnimation(shape('R3'), { ...base, ...more });
					return true;
				} catch {
					return false;
				}
			};
			expect([{}, { color: { rgb: 'FF8000' } }, { fontName: 'Arial' }, { path: 'M 0 0 L 0.25 0.25' }].some(add)).toBe(true);
		}
		expect(xmlOf(document)).toBe(expected[effectClass]);
	});
	it('is what PowerPoint writes for steps, delays, paragraphs and effects that a shape starts', () => {
		const { document, slide, shape } = open({ ooxmlMirror: 'discard' });
		slide.clearAnimations();
		const [a, b, c] = ['R3', 'R4', 'R5'].map(shape) as [PptShape, PptShape, PptShape];
		slide.addAnimation(a, { effect: 'fade', trigger: 'withPrevious' });
		slide.addAnimation(b, { effect: 'fade', trigger: 'afterPrevious' });
		slide.addAnimation(c, { effect: 'fade', trigger: 'afterPrevious', delayMs: 300 });
		slide.addAnimation(a, { effect: 'fly' });
		slide.addAnimation(b, { effect: 'fly', trigger: 'withPrevious' });
		slide.addAnimation(c, { effect: 'fly', trigger: 'afterPrevious' });
		slide.addAnimation(a, { effect: 'spin', onClickOf: b });
		slide.addAnimation(a, { effect: 'spin', onClickOf: b, trigger: 'afterPrevious' });
		slide.addAnimation(b, { effect: 'appear', byParagraph: true });
		const builds = /<p:bldLst>.*/;
		expect(xmlOf(document).replace(builds, '')).toBe(expected.seq!.replace(builds, ''));
		const entries = (xml: string): string[] => xml.match(/<p:bldP [^>]*>/g)!.sort();
		expect(entries(xmlOf(document))).toEqual(entries(expected.seq!));
	});
});

describe('a slide whose animations PowerPoint keeps as OOXML', () => {
	it('lists the effect on a part of a SmartArt graphic', () => {
		const { slide } = open();
		expect(slide.animations).toEqual([expect.objectContaining({ shapeId: 3074, part: '{B8AC3CBE-3159-4D84-87AB-FB218F6F4F1F}', effect: 'appear', effectClass: 'entrance', trigger: 'click', delayMs: 0 })]);
		expect(open({ ooxmlMirror: 'discard' }).slide.animations).toEqual([]);
	});
	it('has the checksum that PowerPoint wrote', () => {
		const node = sheet(open().document);
		const stored = node.children!.find((item) => item.type === 0x2b0d)!.data!;
		expect(timingChecksum(node)).toBe(new DataView(stored.slice().buffer).getUint32(0, true));
	});
	it('refuses changes without a policy', () => {
		const { slide, shape } = open({});
		expect(() => slide.addAnimation(shape('R3'), { effect: 'fade' })).toThrow(/OOXML copy of its animations/);
		expect(() => slide.removeAnimation(0)).toThrow(/OOXML copy of its animations/);
	});
	it('gives the copy up on request', () => {
		const { document, slide, shape } = open({ ooxmlMirror: 'discard' });
		slide.addAnimation(shape('R3'), { effect: 'fade' });
		expect(list(again(document))).toEqual(['R3 fade click']);
		expect(sheet(document).children!.some((node) => node.type === 0x2b0b || node.type === 0x2b0d)).toBe(false);
	});
	it('keeps the copy valid when shapes come and go', () => {
		const { document, slide, shape } = open({});
		slide.addShape({ type: 'rectangle', bounds: { x: 100, y: 100, width: 500, height: 300 } });
		expect(list(again(document))).toEqual(['SA1* appear click']);
		shape('R4').delete();
		expect(list(again(document))).toEqual(['SA1* appear click']);
	});
	it('adds effects at any place', () => {
		const { document, slide, shape } = open();
		slide.addAnimation(shape('R3'), { effect: 'fade', index: 0 });
		slide.addAnimation(shape('R4'), { effect: 'fly', index: 1, trigger: 'withPrevious' });
		slide.addAnimation(shape('R5'), { effect: 'wipe', index: 3, trigger: 'afterPrevious' });
		const now = ['R3 fade click', 'R4 fly withPrevious', 'SA1* appear click', 'R5 wipe afterPrevious'];
		expect(list(document)).toEqual(now);
		expect(list(again(document))).toEqual(now);
		expect(() => slide.addAnimation(shape('R3'), { effect: 'fade', index: 9 })).toThrow(/out of range/);
		slide.addAnimation(shape('R5'), { effect: 'appear', byParagraph: true, index: 2 });
		expect(list(again(document))).toEqual([...now.slice(0, 2), 'R5 appear click', 'R5 appear click', ...now.slice(2)]);
	});
	it('retimes, moves and removes both kinds of effects', () => {
		const { document, slide, shape } = open();
		slide.addAnimation(shape('R3'), { effect: 'fade' });
		slide.addAnimation(shape('R4'), { effect: 'zoom' });
		slide.setAnimationTiming(0, { trigger: 'afterPrevious', delayMs: 400 });
		slide.setAnimationTiming(1, { durationMs: 1200 });
		expect(again(document).slides[0]!.animations).toMatchObject([{ trigger: 'afterPrevious', delayMs: 400 }, { durationMs: 1200 }, { effect: 'zoom' }]);
		expect(timing(document)).toContain('<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>');
		expect(() => slide.setAnimationTiming(0, { durationMs: 500 })).toThrow(/no duration/);
		slide.moveAnimation(0, 1);
		slide.moveAnimation(2, 0);
		expect(list(again(document))).toEqual(['R4 zoom click', 'R3 fade click', 'SA1* appear afterPrevious']);
		slide.removeAnimation(1);
		expect(list(again(document))).toEqual(['R4 zoom click', 'SA1* appear afterPrevious']);
		slide.removeAnimation(1);
		expect(list(again(document))).toEqual(['R4 zoom click']);
		// The time tree now says everything.
		expect(sheet(document).children!.some((node) => node.type === 0x2b0b)).toBe(false);
	});
	it('drops the effects of a deleted shape and follows its text', () => {
		const { document, slide, shape } = open();
		slide.addAnimation(shape('R3'), { effect: 'fade' });
		slide.addAnimation(shape('R5'), { effect: 'appear', byParagraph: true });
		shape('R3').delete();
		shape('R5').text = 'One more\rBeta';
		const [, first, second] = again(document).slides[0]!.animations;
		expect([first!.text, second!.text]).toEqual([{ start: 0, end: 9 }, { start: 9, end: 14 }]);
		expect(timing(document).match(/<p:bldP [^>]*spid="5"[^>]*>/g)).toEqual(['<p:bldP spid="5" grpId="0" build="p"/>']);
		shape('SA1').delete();
		expect(list(again(document))).toEqual(['R5 appear click', 'R5 appear click']);
	});
	it('gives a duplicate its own copy', () => {
		const { document, slide, shape } = open();
		slide.addShape({ type: 'rectangle', bounds: { x: 100, y: 100, width: 500, height: 300 }, name: 'New' });
		slide.addAnimation(shape('New'), { effect: 'fade' });
		slide.duplicate();
		const next = again(document);
		expect(list(next, 1)).toEqual(['SA1* appear click', 'New fade click']);
		const { shapeId } = next.slides[1]!.shapes.find((item) => item.name === 'New')!;
		expect(timing(document, 1)).toContain(`spid="${shapeId}"`);
	});
	it('removes everything on request', () => {
		const { document, slide } = open();
		slide.clearAnimations();
		expect(again(document).slides[0]!.animations).toEqual([]);
		expect(sheet(document).children!.some((node) => node.type === 0x2b0b)).toBe(false);
	});
	it('survives damaged copies', () => {
		const source = fixture('animation-copy.ppt');
		const at = [...source.keys()].find((i) => source[i] === 0 && source[i + 2] === 0x0b && source[i + 3] === 0x2b && source[i + 8] === 0x50)!;
		for (let seed = 1; seed <= 150; seed++) {
			const bytes = source.slice();
			for (let i = 0, value = seed; i < 4; i++) bytes[at + 8 + ((value = (value * 48271) % 0x7fffffff) % 1400)]! ^= 1 << (value % 8);
			const document = new PptDocument(bytes, { ooxmlMirror: 'update' });
			const slide = document.slides[0]!;
			expect(slide.animations.length).toBeLessThanOrEqual(1);
			slide.addAnimation(slide.shapes.find((item) => item.name === 'R3')!, { effect: 'fade' });
			expect(list(again(document))).toContain('R3 fade click');
		}
	});
});
