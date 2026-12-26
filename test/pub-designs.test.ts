import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';

type Part = readonly [tag: number, instance: number, x: number, y: number, width: number, height: number];
interface Group {
	readonly width: number;
	readonly height: number;
	readonly parts: readonly Part[];
}
const fixture = (name: string): URL => new URL(`./fixtures/pub/${name}`, import.meta.url);
/** Groups that Publisher made, as its automation interface reports them. */
const expected = JSON.parse(readFileSync(fixture('designs.expected.json'), 'utf8')) as {
	readonly designs: Readonly<Record<string, readonly Group[]>>;
	readonly stretched: Readonly<Record<string, readonly Group[]>>;
	readonly bars: Readonly<Record<'small' | 'large' | 'smallSelected' | 'largeSelected', readonly (readonly Part[])[]>>;
};
const read = (document: PubDocument): PubDocument => parsePub(document.serialize());
const partsOf = (group: PubShape): Part[] => {
	const { x, y } = group.frame!;
	return group.children.map((shape) => {
		const { tag, instance } = shape.designPart!;
		const frame = shape.frame!;
		return [tag, instance, frame.x - x, frame.y - y, frame.width, frame.height];
	});
};
/**
 * Compare parts by tag and instance, with places to a fifth of a point. Publisher makes the
 * invisible rectangle behind two of its rows of dots 2 percent lower than the dots.
 */
function same(found: readonly Part[], wanted: readonly Part[], ordered = true): void {
	const key = (part: Part): string => `${part[0]}.${part[1]}`;
	const [mine, theirs] = ordered ? [found, wanted] : [found, wanted].map((list) => [...list].sort((a, b) => key(a).localeCompare(key(b))));
	expect(mine!.map(key)).toEqual(theirs!.map(key));
	mine!.forEach((part, i) => part.slice(2).forEach((side, k) => expect(Math.abs(side - (theirs![i]![k + 2] as number)), `${key(part)} side ${k}`).toBeLessThan(part[0] === 1 && k === 3 ? 0.2 + side * 0.02 : 0.2)));
}

describe('Design Gallery objects', () => {
	const kinds = Object.keys(expected.designs).map(Number);
	it.each(kinds)('draws every design of wizard %i where Publisher does', (wizard) => {
		const document = createPub();
		const page = document.pages[0]!;
		expected.designs[wizard]!.forEach((group, i) => {
			page.addDesignObject(wizard, { x: 50, y: 50, width: group.width, height: group.height }, i + 1);
			page.addDesignObject(wizard, { x: 50, y: 50, width: 300, height: 120 }, i + 1);
		});
		const groups = read(document).pages[0]!.shapes;
		expected.designs[wizard]!.forEach((group, i) => {
			expect(groups[2 * i]).toMatchObject({ type: 'group', design: i + 1, designObject: { wizardId: wizard } });
			same(partsOf(groups[2 * i]!), group.parts);
			same(partsOf(groups[2 * i + 1]!), expected.stretched[wizard]![i]!.parts);
		});
	});
	it.each(kinds.filter((wizard) => expected.designs[wizard]!.length > 1))('draws wizard %i again for each other design', (wizard) => {
		const list = expected.designs[wizard]!;
		const document = createPub();
		const pairs = list.flatMap((_, from) => list.map((_, to) => [from + 1, to + 1] as const));
		for (const [from, to] of pairs) document.pages[0]!.addDesignObject(wizard, { x: 50, y: 50, width: list[to - 1]!.width, height: list[to - 1]!.height }, from).setDesign(to);
		const groups = read(document).pages[0]!.shapes;
		pairs.forEach(([, to], i) => {
			expect(groups[i]!.design).toBe(to);
			same(partsOf(groups[i]!), list[to - 1]!.parts, false);
		});
	});
	it('keeps texts, their own formatting and the shapes of the user', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const { parts } = expected.designs[4]![2]!;
		const logo = page.addDesignObject(4, { x: 50, y: 50, width: 108, height: 54 }, 3);
		const place = parts.findIndex((part) => part[0] === 523);
		expect(place).toBeGreaterThanOrEqual(0);
		logo.children[place]!.text!.text = 'Corner Shop';
		const mark = parts.findIndex((part) => part[0] === 529);
		logo.children[mark]!.name = 'mine';
		logo.children[mark]!.setDesignPart(null);
		page.shapes[0]!.setDesign(2);
		const [changed] = read(document).pages[0]!.shapes;
		expect(changed!.children.find((shape) => shape.designPart?.tag === 523)!.text!.text).toBe('Corner Shop');
		expect(changed!.children.some((shape) => shape.name === 'mine')).toBe(true);
	});
	it('refuses designs it has not measured', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const before = document.serialize();
		const frame = { x: 0, y: 0, width: 100, height: 50 };
		expect(() => page.addDesignObject(4, frame, 11)).toThrow(UnsupportedOle2EditError);
		expect(() => page.addDesignObject(35, frame)).toThrow(UnsupportedOle2EditError);
		expect(() => page.addShape('rectangle', frame).setDesign(1)).toThrow(UnsupportedOle2EditError);
		expect(page.shapes).toHaveLength(1);
		expect(document.serialize().length).toBeGreaterThanOrEqual(before.length);
	});
});

describe('calendars', () => {
	const calendars = (): PubDocument => parsePub(new Uint8Array(readFileSync(fixture('calendar.pub'))));
	const daysOf = (group: PubShape): string[][] => {
		const table = group.children.find((shape) => shape.type === 'table')!.table!;
		return Array.from({ length: table.rowCount }, (_, row) => Array.from({ length: table.columnCount }, (_, column) => table.cell(row, column).text.text));
	};
	const make = (year: number, month: number): string[] => {
		const first = new Date(Date.UTC(year, month - 1, 1)).getUTCDay();
		const days = new Date(Date.UTC(year, month, 0)).getUTCDate();
		return [...Array.from({ length: first }, () => ''), ...Array.from({ length: days }, (_, i) => String(i + 1))];
	};
	it.each([
		[2026, 2, 4],
		[2027, 2, 5],
		[2027, 5, 6],
		[2028, 2, 5],
	])('shows %i-%i in %i weeks', (year, month, weeks) => {
		const document = calendars();
		for (const { id } of document.pages[0]!.shapes) document.pages[0]!.shapes.find((shape) => shape.id === id)!.setCalendarMonth({ year, month });
		const groups = read(document).pages[0]!.shapes;
		expect(groups).toHaveLength(2);
		for (const group of groups) {
			const days = daysOf(group);
			expect(days).toHaveLength(weeks + 1);
			const list = days.slice(1).flat();
			expect(list.slice(0, make(year, month).length)).toEqual(make(year, month));
			expect(list.slice(make(year, month).length).every((day) => day === '')).toBe(true);
			expect(group.designObject!.months).toEqual({ first: { year, month }, last: { year, month } });
		}
	});
	it('gives back the month that Publisher drew', () => {
		const before = calendars().pages[0]!.shapes;
		const document = calendars();
		for (const month of [2, 12]) for (const { id } of before) document.pages[0]!.shapes.find((shape) => shape.id === id)!.setCalendarMonth({ year: 2026, month });
		read(document).pages[0]!.shapes.forEach((group, i) => {
			expect(daysOf(group)).toEqual(daysOf(before[i]!));
			expect(group.children.map((shape) => [shape.designPart, shape.text?.text])).toEqual(before[i]!.children.map((shape) => [shape.designPart, shape.text?.text]));
		});
	});
	it('refuses other groups and months', () => {
		const document = calendars();
		const [calendar] = document.pages[0]!.shapes;
		expect(() => calendar!.setCalendarMonth({ year: 2026, month: 13 })).toThrow(UnsupportedOle2EditError);
		const logo = document.pages[0]!.addDesignObject(4, { x: 0, y: 0, width: 108, height: 54 });
		expect(() => logo.setCalendarMonth({ year: 2026, month: 1 })).toThrow(UnsupportedOle2EditError);
	});
});

describe('bars for web navigation', () => {
	const web = (): PubDocument => {
		const document = createPub();
		document.publicationType = 'web';
		return document;
	};
	it.each(['small', 'large'] as const)('draws %s buttons of all 26 designs where Publisher does', (buttons) => {
		const document = web();
		const page = document.pages[0]!;
		for (let design = 1; design <= 26; design++) {
			page.addNavigationBar({ name: `a${design}`, design, buttons, x: 50, y: 50, links: [{ text: 'Home', url: 'http://example.com/' }] });
			page.addNavigationBar({ name: `b${design}`, design, buttons, x: 50, y: 50, links: [{ text: 'Home', pageId: page.id }] });
		}
		const bars = read(document).pages[0]!.shapes;
		for (let i = 0; i < 26; i++) {
			same(partsOf(bars[2 * i]!), expected.bars[buttons][i]!);
			same(partsOf(bars[2 * i + 1]!), expected.bars[`${buttons}Selected`][i]!);
			expect(bars[2 * i]!.navigationBar).toBe(`a${i + 1}`);
		}
	});
	it('puts links on the buttons and shows a bar again on other pages', () => {
		const document = web();
		document.addPage();
		const [first, second] = document.pages.map((page) => page.id);
		const links = [{ text: 'One', pageId: first! }, { text: 'Two', pageId: second! }, { text: 'Out', url: 'http://example.com/out' }];
		document.pages[0]!.addNavigationBar({ name: 'main', design: 9, horizontal: true, buttonsInRow: 2, alignment: 'center', x: 10, y: 20, links });
		document.pages[1]!.addNavigationBar({ name: 'main', x: 30, y: 40, width: 200 });
		const saved = read(document);
		expect(saved.navigationSets).toEqual([{ name: 'main', links, design: 9, buttons: 'small', horizontal: true, buttonsInRow: 2, alignment: 'center' }]);
		const bars = saved.pages.map((page) => page.shapes[0]!);
		expect(bars.map((bar) => bar.navigationBar)).toEqual(['main', 'main']);
		// The button of the page itself leads nowhere.
		expect(bars.map((bar) => bar.children.flatMap((shape) => shape.link ?? []))).toEqual([[{ pageId: second }, { url: 'http://example.com/out' }], [{ pageId: first }, { url: 'http://example.com/out' }]]);
		expect(bars[1]!.frame).toMatchObject({ x: 30, y: 40, height: 50.4 });
		// The third button stands in the middle of its row.
		expect(bars[1]!.children.find((shape) => shape.designPart!.tag === 1683 && shape.designPart!.instance === 1440)!.frame).toMatchObject({ x: 80, y: 65.2, width: 100 });
		// A bar that is copied with its page belongs to the set, too: page, copy and second page, and the hidden first bar.
		saved.pages[0]!.duplicate();
		const copied = read(saved);
		expect(copied.pages.map((page) => page.shapes[0]!.navigationBar)).toEqual(['main', 'main', 'main']);
		copied.pages[1]!.delete();
		copied.pages[0]!.shapes[0]!.delete();
		expect(read(copied).pages.map((page) => page.shapes[0]?.navigationBar)).toEqual([undefined, 'main']);
		bars[1]!.delete();
		expect(read(saved).navigationSets).toHaveLength(1);
		expect(read(saved).pages[2]!.shapes).toHaveLength(0);
	});
	it('writes a bar of texts', () => {
		const document = web();
		const page = document.pages[0]!;
		const links = [{ text: 'Home', url: 'http://example.com/' }, { text: 'This', pageId: page.id }];
		page.addNavigationBar({ name: 'down', buttons: 'text', x: 0, y: 0, links });
		page.addNavigationBar({ name: 'across', buttons: 'text', horizontal: true, x: 0, y: 100, links });
		const texts = read(document).pages[0]!.shapes.map((bar) => bar.children[1]!.text!);
		expect(texts.map((text) => text.text)).toEqual(['Home\rThis', 'Home | This']);
		expect(texts.map((text) => text.links.map(({ url, pageId }) => url ?? pageId))).toEqual([['http://example.com/', page.id], ['http://example.com/', page.id]]);
	});
	it('refuses bars that Publisher would not show', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const bar = { name: 'main', x: 0, y: 0, links: [{ text: 'Home', url: 'http://example.com/' }] };
		expect(document.publicationType).toBe('print');
		expect(() => page.addNavigationBar(bar)).toThrow(/publicationType/u);
		document.publicationType = 'web';
		for (const wrong of [{ ...bar, design: 27 }, { ...bar, links: [] }, { name: 'none', x: 0, y: 0 }, { ...bar, links: [{ text: 'A' }] }, { ...bar, links: [{ text: 'A', pageId: 9999 }] }, { ...bar, buttonsInRow: 2 }, { ...bar, alignment: 'center' as const }, { ...bar, width: 0 }])
			expect(() => page.addNavigationBar(wrong)).toThrow(UnsupportedOle2EditError);
		page.addNavigationBar(bar);
		expect(() => page.addNavigationBar(bar)).toThrow(/already has/u);
		expect(() => (document.publicationType = 'print')).toThrow(UnsupportedOle2EditError);
		expect(page.shapes).toHaveLength(1);
	});
});

describe('links of shapes', () => {
	it('leads to addresses and pages', () => {
		const document = createPub();
		document.addPage();
		document.addPage();
		const page = document.pages[1]!;
		const targets = [
			{ url: 'http://example.com/a#b' }, { url: 'mailto:a@example.com?subject=Hi' }, { url: 'http://example.com/\u00e9\u4e2d' },
			{ pageId: document.pages[2]!.id }, { page: 'first' }, { page: 'last' }, { page: 'next' }, { page: 'previous' },
		] as const;
		targets.forEach((target, i) => page.addShape('rectangle', { x: 10 * i, y: 0, width: 9, height: 9 }).setLink(target));
		const shapes = read(document).pages[1]!.shapes;
		expect(shapes.map((shape) => shape.link)).toEqual(targets);
		shapes[0]!.setLink(null);
		expect(shapes[0]!.link).toBeUndefined();
		for (const wrong of [{ url: '' }, { url: 'a\nb' }, { pageId: 9999 }, { page: 'middle' }]) expect(() => shapes[1]!.setLink(wrong as never)).toThrow(UnsupportedOle2EditError);
	});
});
