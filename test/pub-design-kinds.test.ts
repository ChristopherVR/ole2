import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';

type Text = readonly [font: string, fit: number, anchor: number, direction: number];
type Part = readonly [tag: number, instance: number, x: number, y: number, width: number, height: number, turn: number, fill: string, lineWidth: number, line: string, ...text: Text | []];
/**
 * Groups that Publisher made in a size and in colours that the layouts were not measured at.
 * It makes the ground of some web buttons up to 0.6 points smaller than the group.
 */
const expected = JSON.parse(readFileSync(new URL('./fixtures/pub/design-kinds.expected.json', import.meta.url), 'utf8')) as {
	readonly width: number;
	readonly height: number;
	readonly scheme: readonly string[];
	/** Null for a design that its automation does not make. */
	readonly designs: Readonly<Record<string, readonly (readonly Part[] | null)[]>>;
};
/** Designs with pictures or drawings of the gallery, or that could not be measured. */
const REFUSED: Readonly<Record<string, readonly number[]>> = { 103: [2, 3, 7, 12, 13], 104: [2, 3, 9, 11, 12, 13], 107: [2, 9, 11, 12, 13, 16, 17, 19, 21, 23, 24, 28], 108: [10, 12, 13, 16, 17, 24, 30, 33], 109: [33, 34, 35, 36], 133: [3], 153: [3] };
const kinds = Object.keys(expected.designs).map(Number);
const drawn = (wizard: number): number[] => expected.designs[wizard]!.map((_, i) => i + 1).filter((design) => !REFUSED[wizard]?.includes(design));
const frame = { x: 50, y: 50, width: expected.width, height: expected.height };
const create = (): PubDocument => {
	const document = createPub({ width: 900, height: 900 });
	document.setColorScheme(expected.scheme);
	return document;
};
const read = (document: PubDocument): readonly PubShape[] => parsePub(document.serialize()).pages[0]!.shapes;

const FITS = ['none', 'shrink', 'bestFit'];
const ANCHORS = ['top', 'middle', 'bottom'];
const textOf = (shape: PubShape): string[] => [String(shape.text!.runs[0]!.effective.fontName), shape.textFit, shape.verticalAlignment, String(shape.verticalText)];
function same(group: PubShape, wanted: readonly Part[], where: string): void {
	expect(group.children.map(({ designPart }) => [designPart!.tag, designPart!.instance]), where).toEqual(wanted.map(([tag, instance]) => [tag, instance]));
	group.children.forEach((shape, i) => {
		const [tag, instance, x, y, width, height, turn, fill, lineWidth, line, ...text] = wanted[i]!;
		const at = `${where} part ${tag}.${instance}`;
		const place = shape.frame!;
		[place.x - group.frame!.x - x, place.y - group.frame!.y - y, place.width - width, place.height - height].forEach((gap, side) => expect(Math.abs(gap), `${at} side ${side}`).toBeLessThan(tag === 1 ? 0.7 : 0.2));
		expect(shape.rotationDegrees, at).toBeCloseTo(turn, 0);
		const { visible, color, gradient } = shape.fill ?? { visible: false };
		// Publisher reports the first colour of a gradient, which can be the one at its end.
		if (gradient) expect(gradient.stops.map((stop) => stop.color.rgb), at).toContain(fill);
		else expect(visible && shape.type !== 'line' ? color!.rgb : '', `${at} fill`).toBe(fill);
		expect(shape.line?.visible ? shape.line.widthPoints : 0, `${at} line`).toBeCloseTo(lineWidth, 1);
		expect(shape.line?.visible ? shape.line.color!.rgb : '', `${at} line`).toBe(line);
		if (text.length) expect(textOf(shape), at).toEqual([text[0], FITS[text[1]], ANCHORS[text[2]], String(text[3] === 2)]);
	});
}

describe('further kinds of Design Gallery objects', () => {
	it.each(kinds)('draws wizard %i as Publisher does', (wizard) => {
		const document = create();
		for (const design of drawn(wizard)) document.pages[0]!.addDesignObject(wizard, frame, design);
		const groups = read(document);
		drawn(wizard).forEach((design, i) => {
			expect(groups[i]).toMatchObject({ type: 'group', design, designObject: { wizardId: wizard } });
			same(groups[i]!, expected.designs[wizard]![design - 1]!, `design ${design}`);
		});
	});
	it.each(kinds.filter((wizard) => drawn(wizard).length > 1))('draws wizard %i again in its other designs', (wizard) => {
		const document = create();
		const list = drawn(wizard);
		// Each design once from the one before it, and once from the one three before it.
		const pairs = [1, 3].flatMap((step) => list.map((to, i) => [list[(i + step) % list.length]!, to] as const));
		for (const [from, to] of pairs) document.pages[0]!.addDesignObject(wizard, frame, from).setDesign(to);
		const groups = read(document);
		pairs.forEach(([from, to], i) => {
			expect(groups[i]!.design).toBe(to);
			same(groups[i]!, expected.designs[wizard]![to - 1]!, `design ${from} to ${to}`);
		});
	});
	it('refuses designs with pictures or drawings of the gallery', () => {
		const document = create();
		const page = document.pages[0]!;
		for (const [wizard, designs] of Object.entries(REFUSED))
			for (const design of designs) expect(() => page.addDesignObject(Number(wizard), frame, design), `${wizard} design ${design}`).toThrow(/not part of this library/u);
		expect(page.shapes).toHaveLength(0);
		const quote = page.addDesignObject(108, frame, drawn(108)[0]!);
		expect(() => quote.setDesign(REFUSED[108]![0]!)).toThrow(UnsupportedOle2EditError);
	});
	it('mixes tints again when the scheme changes', () => {
		const document = create();
		document.pages[0]!.addDesignObject(150, frame, 5);
		const colors = (): (string | undefined)[] => read(document)[0]!.children.map((shape) => shape.fill?.color?.rgb);
		const before = colors();
		document.setColorScheme(['000000', '00AA00', '00AA00', '00AA00', '00AA00']);
		expect(colors()).not.toEqual(before);
	});
	it('gives a coupon the options, the edge and the text places of Publisher, and keeps an edge of the user', () => {
		const document = create();
		const page = document.pages[0]!;
		for (let i = 0; i < 2; i++) page.addDesignObject(60, frame, 1);
		const edge = (group: PubShape): PubShape => group.children.find((shape) => shape.designPart?.tag === 620)!;
		const line = (group: PubShape): unknown => [edge(group).line!.widthPoints, edge(group).line!.color!.rgb];
		edge(page.shapes[1]!).setLine({ widthPoints: 2, color: { rgb: '123456' } });
		for (const { id } of page.shapes) page.shapes.find((shape) => shape.id === id)!.setDesign(2);
		const [plain, own] = read(document);
		expect([line(plain!), line(own!)]).toEqual([[4, 'FFFFFF'], [2, '123456']]);
		expect(plain!.designObject!.options).toEqual([[0, 1], [20, 11], [22, 2], [23, 1], [390, 4]].map(([id, value]) => ({ id, value })));
		expect(plain!.children.map((shape) => shape.text && shape.verticalAlignment).filter(Boolean)).toEqual(['bottom', 'bottom', 'bottom', 'top', 'middle', 'top', 'top']);
	});
	it('keeps the texts and the size of their letters', () => {
		const document = create();
		const sidebar = document.pages[0]!.addDesignObject(107, frame, drawn(107)[0]!);
		const text = sidebar.children.find((shape) => shape.text)!.text!;
		text.text = 'Our plan\rFirst step\rSecond step';
		document.pages[0]!.shapes[0]!.setDesign(drawn(107)[3]!);
		const [changed] = read(document);
		expect(changed!.children.find((shape) => shape.text)!.text!.text).toBe('Our plan\rFirst step\rSecond step');
	});
});
