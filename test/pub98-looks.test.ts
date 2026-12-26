import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { parsePub, PubFormatError, readPublisher98, UnsupportedOle2EditError, upgradePublisher98, type PubDocument, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
/** The Publisher 98 file as Publisher itself opens it: every pattern, form, colour mark and line. */
const publisher = parsePub(load('old-looks.pub'));

/** Whether two values are the same but for the rounding of colours, twips and pictures counted in another order. */
function near(a: unknown, b: unknown, key = ''): boolean {
	if (a === b || key === 'pictureIndex') return true;
	if (typeof a === 'number' && typeof b === 'number') return Math.abs(a - b) <= (Math.abs(a) > 60000 ? 200 : Math.abs(a) > 400 ? 2 : 0.06);
	if (key === 'rgb' && typeof a === 'string' && typeof b === 'string') return [0, 2, 4].every((at) => Math.abs(parseInt(a.slice(at, at + 2), 16) - parseInt(b.slice(at, at + 2), 16)) <= 2);
	if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
	return [...new Set([...Object.keys(a), ...Object.keys(b)])].every((name) => near((a as Record<string, unknown>)[name], (b as Record<string, unknown>)[name], name));
}
const seen = <T extends { readonly visible?: boolean }>(look: T | undefined): T | undefined => (look?.visible === false ? undefined : look);
const full = 360 * 65536;
/** Handles without those at the end that are 0, and angles within one turn. */
function handles(shape: PubShape): number[] {
	const all = shape.adjustments.map((value) => (Math.abs(value ?? 0) > 70000 ? (((value ?? 0) % full) + full) % full : (value ?? 0)));
	while (all.length && !all.at(-1)) all.pop();
	return all;
}
const describeShape = (shape: PubShape): Record<string, unknown> => ({
	kind: `${shape.type} ${shape.presetType}`,
	frame: shape.frame,
	turned: (shape.rotationDegrees + 360) % 360,
	flips: [shape.flipHorizontal, shape.flipVertical],
	wrap: shape.wrap,
	handles: handles(shape),
	fill: seen(shape.fill),
	line: seen(shape.line),
	sides: shape.sideLines,
	text: shape.text && { text: shape.text.text, links: shape.text.links, lists: shape.text.paragraphs.map((paragraph) => paragraph.effective.list), kerning: shape.text.runs.map((run) => run.effective.pairKerningFromPoints) },
});
function compare(own: readonly PubShape[], theirs: readonly PubShape[], at: string): string[] {
	const bad = own.length === theirs.length ? [] : [`${at}: ${own.length} shapes for ${theirs.length}`];
	theirs.forEach((shape, i) => {
		if (!own[i]) return;
		const [a, b] = [describeShape(own[i]), describeShape(shape)];
		for (const name of Object.keys(b)) if (!near(a[name], b[name], name)) bad.push(`${at}/${i} ${name}: ${JSON.stringify(a[name])} for ${JSON.stringify(b[name])}`);
		bad.push(...compare(own[i].children, shape.children, `${at}/${i}`));
	});
	return bad;
}
const compareAll = (own: PubDocument): string[] => [...own.pages.flatMap((page, i) => compare(page.shapes, publisher.pages[i]!.shapes, `page ${i}`)), ...compare(own.scratchArea, publisher.scratchArea, 'beside')];

describe.each(['98', '2000'])('looks of a Publisher %s file', (version) => {
	const bytes = load(`old-looks-${version}.pub`);
	const { document, lost } = upgradePublisher98(bytes);
	const again = parsePub(document.serialize());

	it('come out as Publisher opens them', () => {
		expect(lost).toEqual([]);
		expect(again.pages).toHaveLength(3);
		expect(compareAll(again)).toEqual([]);
	});
	it('fill the cells of tables', () => {
		const [own, theirs] = [again, publisher].map((doc) => doc.pages[0]!.shapes.at(-1)!.table!);
		const bad: string[] = [];
		for (let row = 0; row < 6; row++)
			for (let column = 0; column < 12; column++) {
				const [a, b] = [own, theirs].map((table) => seen(table!.cell(row, column).fill));
				if (!near(a, b)) bad.push(`${row},${column}: ${JSON.stringify(a)} for ${JSON.stringify(b)}`);
			}
		expect(bad).toEqual([]);
	});
	it('are named by the reader', () => {
		const shapes = readPublisher98(bytes)!.pages.find((page) => page.kind === 'page')!.shapes;
		const forms = shapes.filter((shape) => shape.type === 'shape');
		expect(new Set(forms.map((shape) => shape.form)).size).toBe(36);
		// Those that no current form is like have the number only.
		expect(new Set(forms.filter((shape) => !shape.presetType).map((shape) => shape.form)).size).toBeGreaterThan(5);
		expect(shapes.filter((shape) => shape.fillColor || shape.patternColor).length).toBeGreaterThan(100);
	});
	it('stop at damaged input with a clear error', () => {
		// A few hundred files with some bytes changed; the seed is fixed.
		let seed = 7;
		const next = (limit: number): number => ((seed = (Math.imul(seed, 1103515245) + 12345) >>> 0), Math.floor((seed / 2 ** 32) * limit));
		let opened = 0;
		for (let round = 0; round < 60; round++) {
			const copy = bytes.slice();
			for (let i = 0; i < 40; i++) copy[1536 + next(copy.length - 1536)] = next(4) ? next(256) : 0xff;
			try {
				upgradePublisher98(copy).document.serialize();
				opened++;
			} catch (error) {
				if (!(error instanceof PubFormatError) && !(error instanceof UnsupportedOle2EditError)) expect(String((error as Error).constructor.name)).toMatch(/^(CompoundFile|Ole2|Unsupported|Pub)/);
			}
		}
		expect(opened).toBeGreaterThan(5);
	});
});
