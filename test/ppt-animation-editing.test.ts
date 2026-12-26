import { describe, expect, it } from 'vitest';
import type { PptAnimationOptions, PptDocument } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { readTag, writeTag } from '../src/ppt/edit/prog-tags.js';
import { atom, childOf, childrenOf, type PptNode } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { shapesOf } from '../src/ppt/edit/shape-tree.js';
import { PptDocument as Document } from '../src/ppt-document.js';
import { describeSlide, editing, expectRefusal, fixture, reopen } from './ppt-editing-helpers.js';

function deck() {
	const document = editing();
	const slide = document.addSlide();
	const shape = (name: string, x: number) => slide.addShape({ type: 'rectangle', name, text: name, bounds: { x, y: 400, width: 800, height: 600 } });
	const [a, b] = [shape('A', 400), shape('B', 1600)];
	const text = slide.addTextBox({ name: 'T', text: 'one\rtwo\r\rfour', bounds: { x: 400, y: 1600, width: 3000, height: 800 } });
	const saved = () => reopen(document).slides.at(-1)!;
	return { document, slide, a: a!, b: b!, text, saved };
}
const short = (slide: PptDocument['slides'][number]): string[] =>
	slide.animations.map((item) => `${slide.shapes.find((shape) => shape.shapeId === item.shapeId)?.name} ${item.effectClass} ${item.effect ?? item.effectId} ${item.trigger}`);
/** Animation records of the last slide. */
function records(document: PptDocument): { tag: PptNode[]; infos: number } {
	const pkg = new PptPackage(document.serialize());
	const sheet = pkg.object(document.slides.at(-1)!.persistId);
	const infos = [...shapesOf(sheet)].filter(({ shape }) => {
		const client = childOf(shape, 0xf011);
		return client && childOf(client, 0x1014);
	}).length;
	return { tag: (readTag(sheet, '___PPT10') ?? []).filter((node) => [0xf144, 0x2b00, 0x2b02].includes(node.type)), infos };
}

const hashes = (document: PptDocument): (number | undefined)[] => {
	const pkg = new PptPackage(document.serialize());
	return document.slides.map((slide) => {
		const node = (readTag(pkg.object(slide.persistId), '___PPT10') ?? []).find((item) => item.type === 0x2b00);
		return node && new DataView(node.data!.buffer, node.data!.byteOffset).getUint32(0, true);
	});
};

describe('PPT animations stored by PowerPoint', () => {
	const objects = () => new Document(fixture('ppt/objects.ppt'), { ooxmlMirror: 'discard' });
	it('reads main and shape-triggered sequences', () => {
		const slide = objects().slides[2]!;
		expect(short(slide)).toEqual(['Box entrance fade click', 'Box emphasis spin afterPrevious', 'Box emphasis growShrink click']);
		expect(slide.animations[2]!.onClickOf).toBe(slide.shapes[1]!.shapeId);
	});
	it('writes the check value PowerPoint writes, sounds included', () => {
		const document = objects();
		const [, sounds, effects] = hashes(document);
		document.slides[2]!.setAnimationTiming(0, { durationMs: 700 });
		document.slides[1]!.addShape({ type: 'rectangle', name: 'New', bounds: { x: 0, y: 0, width: 100, height: 100 } });
		const added = document.slides[1]!.shapes.at(-1)!;
		document.slides[1]!.addAnimation(added, { effect: 'fade' });
		document.slides[1]!.clearAnimations();
		expect(hashes(document)).toEqual([undefined, sounds, effects]);
	});
	it('recomputes the check value of a duplicated slide', () => {
		const document = objects();
		const copy = document.slides[2]!.duplicate();
		const [before] = [hashes(document)[3]];
		expect(before).not.toBe(hashes(document)[2]);
		copy.setAnimationTiming(0, { durationMs: 700 });
		expect(hashes(document)[3]).toBe(before);
		expect(short(copy)).toEqual(short(document.slides[2]!));
	});
	it('drops the player of a deleted sound and keeps the others', () => {
		const document = objects();
		const players = (): number => {
			const tag = readTag(new PptPackage(document.serialize()).object(document.slides[1]!.persistId), '___PPT10') ?? [];
			return tag.flatMap((node) => childrenOf(node, 0xf144)).length;
		};
		const before = players();
		document.slides[1]!.shapes[0]!.delete();
		// Each sound has a player and a sequence that a click on it starts.
		expect(before).toBe(4);
		expect(players()).toBe(2);
		const left = hashes(document)[1];
		document.slides[1]!.clearAnimations();
		expect(hashes(document)[1]).toBe(left);
		document.slides[1]!.shapes[0]!.delete();
		expect(players()).toBe(0);
	});
});

describe('PPT transitions', () => {
	it('reads the default, sets, changes and removes a transition', () => {
		const { document, slide, saved } = deck();
		const before = describeSlide(document.slides[0]!);
		expect(slide.transition).toEqual({ effect: 'none', speed: 'medium', advanceOnClick: true, sound: false });
		slide.setTransition({ effect: 'push', direction: 'down', speed: 'fast', advanceAfterMs: 2500, advanceOnClick: false });
		expect(saved().transition).toEqual({ effect: 'push', direction: 'down', speed: 'fast', advanceAfterMs: 2500, advanceOnClick: false, sound: false });
		slide.setTransition({ effect: 'wheel', spokes: 8, advanceAfterMs: null });
		expect(saved().transition).toEqual({ effect: 'wheel', spokes: 8, speed: 'fast', advanceOnClick: false, sound: false });
		slide.setTransition({ effect: 'strips' });
		expect(saved().transition.direction).toBe('leftUp');
		slide.setTransition({ effect: 'none' });
		expect(saved().transition).toMatchObject({ effect: 'none', speed: 'fast' });
		expect(describeSlide(reopen(document).slides[0]!)).toEqual(before);
	});
	it('hides a slide without touching its transition', () => {
		const { slide, saved } = deck();
		slide.setTransition({ effect: 'cutThroughBlack' });
		slide.hidden = true;
		expect([saved().hidden, saved().transition.effect]).toEqual([true, 'cutThroughBlack']);
		slide.hidden = false;
		expect(saved().hidden).toBe(false);
	});
	it('refuses unknown values atomically', () => {
		const { document, slide } = deck();
		expectRefusal(document, () => slide.setTransition({ effect: 'toString' as never }), /Unknown transition effect/);
		expectRefusal(document, () => slide.setTransition({ effect: 'push', direction: 'in' }), /does not have that direction/);
		expectRefusal(document, () => slide.setTransition({ effect: 'wheel', spokes: 5 }), /1, 2, 3, 4 or 8/);
		expectRefusal(document, () => slide.setTransition({ advanceAfterMs: -1 }), /Slide time/);
		expectRefusal(document, () => slide.setTransition({ speed: 'warp' as never }), /speed/);
	});
});

describe('PPT animations', () => {
	const effects: PptAnimationOptions[] = [
		...(['appear', 'fly', 'blinds', 'dissolve', 'fade', 'split', 'wipe', 'zoom'] as const).flatMap((effect) => [{ effect }, { effect, effectClass: 'exit' as const }]),
		...(['growShrink', 'spin', 'transparency', 'boldFlash', 'teeter'] as const).map((effect) => ({ effect })),
		{ effect: 'fillColor', color: { rgb: 'FF8000' } },
	];
	it('adds every supported effect', () => {
		const { document, slide, a, saved } = deck();
		for (const options of effects) slide.addAnimation(a, options);
		expect(saved().animations.map(({ effect, effectClass }) => [effect, effectClass])).toEqual(
			effects.map(({ effect, effectClass }, i) => [effect, effectClass ?? (i < 16 ? 'entrance' : 'emphasis')]),
		);
		expect(saved().animations[1]).toEqual({ shapeId: a.shapeId, effectClass: 'exit', effect: 'appear', effectId: 1, trigger: 'click', delayMs: 0 });
		expect(saved().animations[2]).toMatchObject({ direction: 'bottom', durationMs: 500 });
		expect(records(document).tag.map((node) => node.type)).toEqual([0x2b00, 0xf144, 0x2b02]);
	});
	it.each(['top', 'right', 'bottom', 'left', 'topLeft', 'topRight', 'bottomLeft', 'bottomRight'] as const)('keeps the direction %s', (direction) => {
		const { slide, a, saved } = deck();
		slide.addAnimation(a, { effect: 'fly', direction, durationMs: 750 });
		expect(saved().animations[0]).toMatchObject({ direction, durationMs: 750 });
	});
	it('orders, retimes and moves effects', () => {
		const { slide, a, b, saved } = deck();
		slide.addAnimation(a, { effect: 'fade', trigger: 'afterPrevious', delayMs: 500 });
		slide.addAnimation(b, { effect: 'wipe', direction: 'left' });
		slide.addAnimation(a, { effect: 'spin', amount: -90, trigger: 'afterPrevious' });
		slide.addAnimation(b, { effect: 'fade', effectClass: 'exit', index: 1, durationMs: 900 });
		expect(short(saved())).toEqual(['A entrance fade afterPrevious', 'B exit fade click', 'B entrance wipe click', 'A emphasis spin afterPrevious']);
		slide.moveAnimation(1, 3);
		slide.setAnimationTiming(3, { trigger: 'withPrevious', delayMs: 100, durationMs: 1800 });
		expect(short(saved())).toEqual(['A entrance fade afterPrevious', 'B entrance wipe click', 'A emphasis spin afterPrevious', 'B exit fade withPrevious']);
		expect(saved().animations[3]).toMatchObject({ delayMs: 100, durationMs: 1800 });
	});
	it('animates text by paragraph and follows text edits', () => {
		const { slide, text, saved } = deck();
		slide.addAnimation(text, { effect: 'fade', byParagraph: true });
		const ranges = () => saved().animations.map((item) => [item.text!.start, item.text!.end]);
		expect(ranges()).toEqual([[0, 4], [4, 8], [9, 14]]);
		text.texts[0]!.replaceText(0, 3, 'a longer one');
		expect(ranges()).toEqual([[0, 13], [13, 17], [18, 23]]);
		text.texts[0]!.replaceText(13, 17, '');
		expect(ranges()).toEqual([[0, 13], [14, 19]]);
		text.text = 'x';
		expect(ranges().length).toBeLessThanOrEqual(1);
	});
	it('removes effects one by one, for a deleted shape, and all at once', () => {
		const { document, slide, a, b, saved } = deck();
		slide.addAnimation(a, { effect: 'fade' });
		slide.addAnimation(b, { effect: 'fly', trigger: 'afterPrevious' });
		slide.addAnimation(a, { effect: 'spin' });
		slide.addAnimation(b, { effect: 'fade', effectClass: 'exit' });
		expect(records(document).infos).toBe(2);
		slide.removeAnimation(3);
		a.delete();
		expect(short(saved())).toEqual(['B entrance fly afterPrevious']);
		expect(records(document).infos).toBe(1);
		expect(childrenOf(records(document).tag[2]!, 0x2b08)).toHaveLength(1);
		slide.addAnimation(b, { effect: 'spin' });
		slide.clearAnimations();
		expect(saved().animations).toEqual([]);
		expect(records(document)).toEqual({ tag: [], infos: 0 });
	});
	it('copies animations with a duplicated slide', () => {
		const { slide, a } = deck();
		slide.addAnimation(a, { effect: 'fade' });
		const copy = slide.duplicate();
		copy.addAnimation(copy.shapes.find((shape) => shape.name === 'B')!, { effect: 'wipe' });
		expect(short(copy)).toEqual(['A entrance fade click', 'B entrance wipe click']);
		expect(short(slide)).toEqual(['A entrance fade click']);
	});
	it('reads the records of older versions and converts them on the first edit', () => {
		const { document, slide, a, b } = deck();
		slide.addAnimation(a, { effect: 'fly', direction: 'left' });
		slide.addAnimation(b, { effect: 'split', direction: 'verticalOut', trigger: 'afterPrevious', delayMs: 300 });
		// PowerPoint 2000 only knows the record on the shape.
		const session = new EditSession(new PptPackage(document.serialize()), true);
		writeTag(session.edit(slide.persistId), '___PPT10', []);
		const old = new Document(session.commit(session.pkg.baseline));
		const last = () => reopen(old).slides.at(-1)!;
		expect(last().animations).toMatchObject([
			{ effect: 'fly', direction: 'left', trigger: 'click' },
			{ effect: 'split', direction: 'verticalOut', trigger: 'afterPrevious', delayMs: 300 },
		]);
		old.slides.at(-1)!.addAnimation(old.slides.at(-1)!.shapes[0]!, { effect: 'spin' });
		expect(short(last())).toEqual(['A entrance fly click', 'B entrance split afterPrevious', 'A emphasis spin click']);
		old.slides.at(-1)!.removeAnimation(0);
		expect(last().animations).toHaveLength(2);
	});
	it('drops an OOXML copy of the animations only when asked to', () => {
		const { document, slide, a } = deck();
		slide.addAnimation(a, { effect: 'fade' });
		const session = new EditSession(new PptPackage(document.serialize()), true);
		const sheet = session.edit(slide.persistId);
		writeTag(sheet, '___PPT10', [...readTag(sheet, '___PPT10')!, atom(0x2b0b, new Uint8Array(4)), atom(0x2b0d, new Uint8Array(4))]);
		const mirrored = new Document(session.commit(session.pkg.baseline));
		expectRefusal(mirrored, () => mirrored.slides.at(-1)!.removeAnimation(0), /OOXML copy of its animations/);
		mirrored.ooxmlMirror = 'discard';
		mirrored.slides.at(-1)!.setAnimationTiming(0, { delayMs: 10 });
		expect((readTag(new PptPackage(mirrored.serialize()).object(slide.persistId), '___PPT10') ?? []).map((node) => node.type)).toEqual([0x2b00, 0xf144, 0x2b02]);
	});
	it('refuses invalid effects atomically', () => {
		const { document, slide, a, b, text } = deck();
		const other = document.slides[0]!.shapes[0]!;
		expectRefusal(document, () => slide.addAnimation(other, { effect: 'fade' }), /not on this slide/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'explode' as never }), /Unknown/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'spin', effectClass: 'exit' }), /Unknown exit effect/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'wipe', direction: 'topLeft' }), /direction/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'appear', durationMs: 500 }), /no duration/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'fillColor' }), /RRGGBB/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'fade', delayMs: -1 }), /delay/);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'fade', trigger: 'later' as never }), /trigger/);
		expectRefusal(document, () => slide.removeAnimation(0), /no such animation/);
		const group = slide.group([a, b]);
		expectRefusal(document, () => slide.addAnimation(a, { effect: 'fade' }), /animate the group/);
		expectRefusal(document, () => slide.addAnimation(group, { effect: 'fade', byParagraph: true }), /no text/);
		// PowerPoint 16 opens and saves an effect that a member of a group starts.
		slide.addAnimation(text, { effect: 'appear', onClickOf: a });
		expect(reopen(document).slides.at(-1)!.animations).toMatchObject([{ shapeId: text.shapeId, onClickOf: a.shapeId }]);
		slide.removeAnimation(0);
		slide.addAnimation(text, { effect: 'fade' });
		expectRefusal(document, () => slide.moveAnimation(0, 1), /out of range/);
	});
});
