import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt, pptAnimationEffects, type PptAnimationOptions } from '../src/index.js';
import type { PptDocument } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf } from '../src/ppt/edit/record-node.js';
import { editing, expectRefusal, reopen } from './ppt-editing-helpers.js';

const at = (x: number, y = 400, width = 800, height = 600) => ({ x, y, width, height });
const wave = (samples = 800): Uint8Array => {
	const data = new Uint8Array(44 + samples).fill(128, 44);
	const view = new DataView(data.buffer);
	const text = (offset: number, value: string) => data.set(new TextEncoder().encode(value), offset);
	text(0, 'RIFF');
	view.setUint32(4, 36 + samples, true);
	text(8, 'WAVEfmt ');
	for (const [offset, value] of [[16, 16], [20, 0x10001], [24, 8000], [28, 8000], [32, 0x80001], [40, samples]] as const) view.setUint32(offset, value, true);
	text(36, 'data');
	return data;
};
const sounds = (document: PptDocument): number =>
	(childOf(new PptPackage(document.serialize()).document, 0x07e4)?.children ?? []).filter((node) => node.type === 0x07e6).length;
const defaults = { start: 'whenClicked', loop: false, rewind: false, hideWhenStopped: false, volume: 0.8, muted: false, fullScreen: false };

describe('PPT sounds and movies', () => {
	it('inserts embedded and linked sounds and linked movies', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addSound({ data: wave(), fileName: 'ping.wav', bounds: at(400), name: 'Ping' });
		slide.addSound({ path: 'C:\\media\\song.mp3', bounds: at(1600), name: 'Song', playback: { start: 'inSequence', stopAfterSlides: 3, volume: 0.5 } });
		slide.addMovie({ path: 'C:\\media\\film.avi', bounds: at(2800), name: 'Film', playback: { start: 'automatically', rewind: true, loop: true, fullScreen: true, muted: true } });
		const [ping, song, film] = reopen(document).slides[0]!.objects;
		expect([ping!.kind, ping!.file?.name, ping!.file?.data.length, ping!.playback]).toEqual(['sound', 'ping.wav', 844, defaults]);
		expect([song!.kind, song!.path, song!.playback]).toEqual(['linkedSound', 'C:\\media\\song.mp3', { ...defaults, start: 'inSequence', stopAfterSlides: 3, volume: 0.5 }]);
		expect([film!.kind, film!.path, film!.playback]).toEqual(['movie', 'C:\\media\\film.avi', { ...defaults, start: 'automatically', rewind: true, loop: true, fullScreen: true, muted: true }]);
		// A click pauses the movie, also when it starts by itself.
		expect(slide.animations.map((item) => [item.effectId, item.trigger, item.onClickOf !== undefined])).toEqual([
			[1, 'click', false],
			[1, 'afterPrevious', false],
			[1, 'click', true],
			[2, 'click', true],
		]);
	});
	it('changes how a sound plays and back again', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const box = slide.addShape({ type: 'rectangle', bounds: at(400) });
		slide.addAnimation(box, { effect: 'fade' });
		const sound = slide.addSound({ data: wave(), bounds: at(1600) }).object!;
		sound.setPlayback({ start: 'automatically', hideWhenStopped: true, stopAfterSlides: 5 });
		expect(sound.playback).toEqual({ ...defaults, start: 'automatically', hideWhenStopped: true, stopAfterSlides: 5 });
		expect(slide.animations.map((item) => item.effectClass)).toEqual(['entrance', 'media']);
		sound.setPlayback({ start: 'whenClicked', stopAfterSlides: null, hideWhenStopped: false });
		expect(reopen(document).slides[0]!.objects[0]!.playback).toEqual(defaults);
		expect(slide.animations.map((item) => item.onClickOf)).toEqual([undefined, sound.shape.shapeId]);
		expect(box.object).toBeUndefined();
	});
	it('copies and removes media with their slide and shape', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addSound({ data: wave(), bounds: at(400), playback: { start: 'automatically' } });
		const copy = slide.duplicate();
		expect(copy.objects[0]!.playback).toEqual({ ...defaults, start: 'automatically' });
		slide.shapes[0]!.delete();
		expect([slide.animations, sounds(document)]).toEqual([[], 1]);
		copy.delete();
		expect(sounds(document)).toBe(0);
	});
	it('edits the sound of a transition', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.setTransition({ effect: 'fade', sound: { data: wave(), name: 'whoosh.wav', loop: true } });
		const saved = reopen(document).slides[0]!;
		expect(saved.transition).toMatchObject({ effect: 'fade', sound: true, soundLoops: true });
		expect([saved.transitionSound?.name, saved.transitionSound?.data.length]).toEqual(['whoosh.wav', 844]);
		slide.setTransition({ sound: { data: wave(80) } });
		expect([slide.transition.soundLoops, slide.transitionSound?.data.length, sounds(document)]).toEqual([undefined, 124, 1]);
		slide.setTransition({ sound: 'stop' });
		expect([slide.transition, sounds(document)]).toEqual([{ effect: 'fade', speed: 'medium', advanceOnClick: true, sound: false, stopsSound: true }, 0]);
		slide.setTransition({ sound: null });
		expect(slide.transition.stopsSound).toBeUndefined();
	});
	it('keeps media in a protected file', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addSound({ data: wave(), bounds: at(400), playback: { start: 'automatically' } });
		slide.addAnimation(slide.addShape({ type: 'rectangle', bounds: at(1600) }), { effect: 'pathHeart', onClickOf: slide.shapes[0]! });
		const saved = parsePpt(document.serialize({ password: 'secret' }), { password: 'secret' }).slides[0]!;
		expect(saved.objects[0]!.file?.data.length).toBe(844);
		expect(saved.animations).toEqual(slide.animations);
	}, 30_000);
	it('refuses unusable media atomically', () => {
		const document = editing();
		const slide = document.addSlide();
		const sound = slide.addSound({ data: wave(), bounds: at(400) }).object!;
		expectRefusal(document, () => slide.addSound({ data: new Uint8Array(100), bounds: at(400) }), /WAV/);
		expectRefusal(document, () => slide.addSound({ bounds: at(400) }), /either/);
		expectRefusal(document, () => slide.addMovie({ path: '', bounds: at(400) }), /path/);
		expectRefusal(document, () => sound.setPlayback({ volume: 2 }), /Volume/);
		expectRefusal(document, () => sound.setPlayback({ fullScreen: true }), /movie/);
		expectRefusal(document, () => sound.setPlayback({ start: 'later' as never }), /start/);
		expectRefusal(document, () => slide.setTransition({ sound: { data: new Uint8Array(4) } }), /WAV/);
	});
});

describe('PPT animation presets', () => {
	const extras = (effect: string): Partial<PptAnimationOptions> => (effect === 'font' ? { fontName: 'Verdana' } : effect === 'customPath' ? { path: 'M 0 0 L 0.1 0.2 E' } : {});
	it('uses the motion paths that PowerPoint 16 writes', () => {
		const slide = createPpt().addSlide();
		const box = slide.addShape({ type: 'rectangle', bounds: at(400) });
		const path = (effect: PptAnimationOptions['effect']) => {
			slide.addAnimation(box, { effect, effectClass: 'motionPath' } as PptAnimationOptions);
			return slide.animations.at(-1)!.path;
		};
		expect(path('pathSCurve2' as never)).toBe('M 0 0 C 0 0.035 0.028 0.062 0.062 0.062 C 0.097 0.062 0.125 0.035 0.125 0 C 0.125 -0.035 0.153 -0.062 0.188 -0.062 C 0.222 -0.062 0.25 -0.035 0.25 0 E');
		expect(path('pathRightTriangle' as never)).toBe('M 0 0 L 0 -0.147 L 0.25 0 L 0 0 Z');
		expect(path('pathBounceRight' as never)).toMatch(/^M 0 0 c 0\.004 -0\.008 0\.018 -0\.016 0\.023 -0\.016 /);
	});
	it.each(['entrance', 'exit', 'emphasis', 'motionPath'] as const)('adds and names every %s effect', (effectClass) => {
		const document = createPpt();
		const slide = document.addSlide();
		const box = slide.addShape({ type: 'rectangle', bounds: at(400), text: 'Text' });
		const names = pptAnimationEffects[effectClass];
		for (const effect of names) {
			const options = { effect, effectClass, ...extras(effect) } as PptAnimationOptions;
			try {
				slide.addAnimation(box, options);
			} catch {
				slide.addAnimation(box, { ...options, color: { rgb: '3366CC' } });
			}
		}
		const read = reopen(document).slides[0]!.animations;
		expect(read.map((item) => [item.effectClass, item.effect])).toEqual(names.map((name) => [effectClass, name]));
	}, 30_000);
	it('keeps directions, spokes, lengths and paths', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const box = slide.addShape({ type: 'rectangle', bounds: at(400) });
		slide.addAnimation(box, { effect: 'zoom', direction: 'outBottom' });
		slide.addAnimation(box, { effect: 'zoom', effectClass: 'exit', direction: 'inBottom', durationMs: 900 });
		slide.addAnimation(box, { effect: 'wheel', spokes: 4 });
		slide.addAnimation(box, { effect: 'customPath', path: 'M 0 0 C 0.1 0 0.2 0.1 0.2 0.2 Z', durationMs: 700 });
		slide.setAnimationTiming(3, { path: 'M 0 0 L -.5 0 E' });
		expect(reopen(document).slides[0]!.animations).toMatchObject([
			{ effect: 'zoom', direction: 'outBottom', durationMs: 500 },
			{ effect: 'zoom', direction: 'inBottom', durationMs: 900 },
			{ effect: 'wheel', spokes: 4, durationMs: 2000 },
			{ effect: 'customPath', path: 'M 0 0 L -.5 0 E', durationMs: 700 },
		]);
	});
	it('starts effects by clicking another shape', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const [box, button] = [slide.addShape({ type: 'rectangle', bounds: at(400) }), slide.addShape({ type: 'ellipse', bounds: at(1600) })];
		slide.addAnimation(box, { effect: 'fade', onClickOf: button });
		slide.addAnimation(box, { effect: 'spin', onClickOf: button.shapeId, trigger: 'afterPrevious' });
		slide.addAnimation(box, { effect: 'pathRight' });
		slide.addAnimation(button, { effect: 'teeter', onClickOf: button });
		const names = () => reopen(document).slides[0]!.animations.map((item) => [item.effect, item.trigger, item.onClickOf]);
		const by = button.shapeId;
		expect(names()).toEqual([['pathRight', 'click', undefined], ['fade', 'click', by], ['spin', 'afterPrevious', by], ['teeter', 'click', by]]);
		slide.moveAnimation(3, 1);
		slide.setAnimationTiming(3, { trigger: 'withPrevious' });
		expect(names()).toEqual([['pathRight', 'click', undefined], ['teeter', 'click', by], ['fade', 'click', by], ['spin', 'withPrevious', by]]);
		expectRefusal(document, () => slide.setAnimationTiming(1, { trigger: 'withPrevious' }), /wait for the click/);
		expectRefusal(document, () => slide.moveAnimation(0, 1), /main sequence/);
		button.delete();
		expect(names()).toEqual([['pathRight', 'click', undefined]]);
	});
	it('refuses options that an effect does not have', () => {
		const document = editing();
		const slide = document.addSlide();
		const [a, b] = [slide.addShape({ type: 'rectangle', bounds: at(400) }), slide.addShape({ type: 'rectangle', bounds: at(1600) })];
		const refuse = (options: PptAnimationOptions, reason: RegExp) => expectRefusal(document, () => slide.addAnimation(a, options), reason);
		refuse({ effect: 'customPath' }, /needs its path/);
		for (const path of ['L 0 0 E', 'M 0 0 L 1', 'M 0 0 Q 1 1 E', 'M 0 0 Z L 1 1', 'M 0 x', 'M 0 0 L 1e9 0'])
			refuse({ effect: 'customPath', path }, /Motion path must/);
		refuse({ effect: 'pathHeart', path: 'M 0 0 E' }, /customPath/);
		refuse({ effect: 'wheel', spokes: 5 }, /spokes/);
		refuse({ effect: 'font' }, /font name/);
		refuse({ effect: 'colorBlend' }, /RRGGBB/);
		refuse({ effect: 'fade', onClickOf: 1 }, /not on this slide/);
		slide.group([a, b]);
		refuse({ effect: 'fade' }, /animate the group/);
		const other = slide.addShape({ type: 'rectangle', bounds: at(2800) });
		// Measured in PowerPoint 16: a member of a group can start an effect.
		slide.addAnimation(other, { effect: 'fade', onClickOf: a });
		expect(slide.animations.at(-1)!.onClickOf).toBe(a.shapeId);
	});
});
