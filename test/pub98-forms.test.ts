import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, readPublisher98, UnsupportedOle2EditError, upgradePublisher98, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
/** The Publisher 98 file as Publisher itself brought it to the current format. */
const publisher = parsePub(load('old-forms.pub'));
const turn = 360 * 65536;

function same(own: readonly PubShape[], theirs: readonly PubShape[]): void {
	expect(own.map((shape) => [shape.type, shape.presetType])).toEqual(theirs.map((shape) => [shape.type, shape.presetType]));
	own.forEach((shape, i) => {
		const other = theirs[i]!;
		for (const side of ['x', 'y', 'width', 'height'] as const) expect(shape.frame[side]).toBeCloseTo(other.frame[side], 0);
		expect(shape.rotationDegrees).toBeCloseTo(other.rotationDegrees, 1);
		expect([shape.flipHorizontal, shape.flipVertical, shape.wrap]).toEqual([other.flipHorizontal, other.flipVertical, other.wrap]);
		if (shape.type !== 'group' && shape.type !== 'table') {
			const color = (value: string | undefined): number[] => [0, 2, 4].map((at) => parseInt((value ?? '000000').slice(at, at + 2), 16));
			const near = (a: string | undefined, b: string | undefined): void => color(a).forEach((part, k) => expect(Math.abs(part - color(b)[k]!)).toBeLessThanOrEqual(1));
			const [fill, wanted] = [shape.fill, other.fill];
			expect([fill?.visible, fill?.visible && fill.type, fill?.pattern]).toEqual([wanted?.visible, wanted?.visible && wanted.type, wanted?.pattern]);
			if (fill?.visible) near(fill.color?.rgb, wanted?.color?.rgb);
			if (shape.line.visible || other.line.visible) {
				near(shape.line.color?.rgb, other.line.color?.rgb);
				expect([shape.line.start, shape.line.end]).toEqual([other.line.start, other.line.end]);
			}
		}
		if (shape.type === 'picture') for (const side of ['left', 'top', 'right', 'bottom'] as const) expect(shape.crop[side]).toBeCloseTo(other.crop[side], 3);
		other.adjustments.forEach((value, k) => {
			// Publisher states an angle once around the other way.
			const angle = shape.presetType === 'blockArc' && k === 0;
			const wrapped = (number: number | undefined): number => (angle ? (((number ?? turn / 2) % turn) + turn) % turn : (number ?? 0));
			expect(Math.abs(wrapped(shape.adjustments[k]) - wrapped(value))).toBeLessThan(angle ? 100 : 3);
		});
		same(shape.children, other.children);
	});
}

describe.each(['98', '2000'])('forms of a Publisher %s file', (version) => {
	const { document, lost } = upgradePublisher98(load(`old-forms-${version}.pub`));
	const again = parsePub(document.serialize());

	it('come out as Publisher opens them, without a loss', () => {
		expect(lost).toEqual([]);
		same(again.pages[0]!.shapes, publisher.pages[0]!.shapes);
	});
	it('keep margin guides, columns and rows', () => {
		const guides = { margins: { left: 31, top: 42, right: 53, bottom: 64 }, columns: 3, rows: 2, columnGapPoints: 11, rowGapPoints: 13 };
		expect(readPublisher98(load(`old-forms-${version}.pub`))!.pages.find((page) => page.kind === 'master')!.layoutGuides).toEqual(guides);
		expect(again.masterPages[0]!.layoutGuides).toEqual(guides);
		expect(publisher.masterPages[0]!.layoutGuides).toEqual(guides);
	});
	it('keep tinted and shaded text colours', () => {
		const colors = (doc: typeof again): (string | undefined)[] => doc.pages[0]!.shapes.at(-1)!.text!.runs.map((run) => run.effective.color?.rgb);
		const [own, theirs] = [colors(again), colors(publisher)];
		expect(own).toHaveLength(theirs.length);
		own.forEach((rgb, i) => [0, 2, 4].forEach((at) => expect(Math.abs(parseInt((rgb ?? '0').slice(at, at + 2) || '0', 16) - parseInt((theirs[i] ?? '0').slice(at, at + 2) || '0', 16))).toBeLessThanOrEqual(1)));
	});
});

describe('layout guides', () => {
	it('are changed on a master page and spread as Publisher spreads them', () => {
		const document = createPub();
		const master = document.masterPages[0]!;
		expect(document.pages[0]!.layoutGuides).toBeUndefined();
		master.setLayoutGuides({ margins: { left: 40, top: 20 }, columns: 4, rows: 2, columnGapPoints: 12, rowGapPoints: 6 });
		const saved = parsePub(document.serialize()).masterPages[0]!;
		expect(saved.layoutGuides).toEqual({ margins: { left: 40, top: 20, right: 36, bottom: 36 }, columns: 4, rows: 2, columnGapPoints: 12, rowGapPoints: 6 });
	});
	it('refuse what does not fit', () => {
		const document = createPub();
		expect(() => document.pages[0]!.setLayoutGuides({ columns: 2 })).toThrow(UnsupportedOle2EditError);
		for (const change of [{ columns: 0 }, { rows: 1.5 }, { margins: { left: 5000 } }, { columns: 9, columnGapPoints: 100 }, { margins: { top: -1 } }])
			expect(() => document.masterPages[0]!.setLayoutGuides(change)).toThrow(UnsupportedOle2EditError);
	});
});
