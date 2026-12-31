import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, pubDesignPictureNames, UnsupportedOle2EditError, type PubDesignPictures, type PubDocument, type PubShape } from '../src/index.js';
import { getProp } from '../src/ppt/edit/shape-props.js';
import { PubSession } from '../src/pub/session.js';
import { SHAPE } from '../src/pub/shape-fields.js';

/** A table also has the width of its first column, the height of its first row and its number of rows. */
type Part = readonly [tag: number, instance: number, depth: number, x: number, y: number, width: number, height: number, turn: number, fill: string, lineWidth: number, line: string, ...text: (string | number)[]];
/** Groups that Publisher made in a size and in colours that the layouts were not measured at. */
const expected = JSON.parse(readFileSync(new URL('./fixtures/pub/design-gallery.expected.json', import.meta.url), 'utf8')) as {
	readonly width: number;
	readonly height: number;
	readonly scheme: readonly string[];
	readonly designs: Readonly<Record<string, Readonly<Record<string, readonly Part[]>>>>;
};
const kinds = Object.keys(expected.designs).map(Number);
const designsOf = (wizard: number): number[] => Object.keys(expected.designs[wizard]!).map(Number);
const frame = { x: 50, y: 50, width: expected.width, height: expected.height };
const month = { year: 2026, month: 12 };
const CALENDARS = [35, 77];
/** One pixel: the pictures of the gallery are not ours. */
const PIXEL = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (letter) => letter.charCodeAt(0));
const picturesFor = (wizard: number, design: number): PubDesignPictures => Object.fromEntries(pubDesignPictureNames(wizard, design).needed.map((name) => [name, PIXEL]));

const create = (): PubDocument => {
	const document = createPub({ width: 900, height: 900 });
	document.setColorScheme(expected.scheme);
	return document;
};
const add = (document: PubDocument, wizard: number, design: number): PubShape =>
	document.pages[0]!.addDesignObject(wizard, frame, design, { pictures: picturesFor(wizard, design), ...(CALENDARS.includes(wizard) ? { month } : {}) });
const read = (document: PubDocument): readonly PubShape[] => parsePub(document.serialize()).pages[0]!.shapes;
const inside = (group: PubShape, depth = 0): (readonly [PubShape, number])[] => group.children.flatMap((shape) => [[shape, depth] as const, ...(shape.type === 'group' ? inside(shape, depth + 1) : [])]);

/** Shapes that Publisher draws as one with others, or that turn, end a little elsewhere. */
const NEAR = 0.8;
function same(group: PubShape, wanted: readonly Part[], where: string): void {
	const parts = inside(group);
	// Publisher leaves the name of the business without a part.
	const keyOf = (tag: number, instance: number, depth: number): string => (tag && tag !== 7 ? `${tag}.${instance}.${depth}` : `name.${depth}`);
	expect(parts.map(([{ designPart: part }, depth]) => keyOf(part?.tag ?? 0, part?.instance ?? 0, depth)), where).toEqual(wanted.map(([tag, instance, depth]) => keyOf(tag, instance, depth)));
	const ground = group.children[0]!.designPart!.tag === 1 ? group.children[0]!.frame : group.frame;
	parts.forEach(([shape], i) => {
		const [tag, instance, , x, y, width, height, turn, fill, lineWidth, line, font, size, ...table] = wanted[i]!;
		const at = `${where} part ${tag}.${instance}`;
		const place = shape.frame!;
		[place.x - ground.x - x, place.y - ground.y - y, place.width - width, place.height - height].forEach((gap, side) => expect(Math.abs(gap), `${at} side ${side}`).toBeLessThan(NEAR));
		expect(Math.round(shape.rotationDegrees), at).toBe(turn);
		const isPlain = !['group', 'table', 'formControl'].includes(shape.type);
		if (shape.type !== 'picture') {
			const { gradient, color, visible } = isPlain && shape.type !== 'line' ? shape.fill! : { visible: false };
			expect(visible ? (gradient?.stops.map((stop) => stop.color.rgb).join() ?? color!.rgb) : '', `${at} fill`).toBe(fill);
		}
		expect(isPlain && shape.line?.visible ? shape.line.widthPoints : 0, `${at} line`).toBeCloseTo(lineWidth, 0);
		expect(isPlain && shape.line?.visible ? shape.line.color!.rgb : '', `${at} line`).toBe(line);
		const letters = (shape.type === 'table' ? shape.table!.cell(1, 0).text : shape.type === 'textBox' ? shape.text : undefined)?.runs[0]?.effective;
		if (font && letters) {
			expect(letters.fontName, at).toBe(font);
			// Publisher fits a few texts of forms once, to a tenth of a point.
			if (size) expect(Math.abs(letters.fontSizePoints! - Number(size)), `${at} letters`).toBeLessThan(0.3);
		}
		if (table.length) {
			const [column, row, rows, ...weeks] = table as number[];
			expect(shape.table!.columnWidths[0], at).toBeCloseTo(column!, 0);
			expect(Math.abs(shape.table!.rowHeights[0]! - row!), at).toBeLessThan(2.5);
			expect(shape.table!.rowCount, at).toBe(rows);
			if (weeks.length) {
				const [slant, tracking] = (weeks as unknown[]).splice(-2);
				weeks.forEach((height, week) => expect(Math.abs(shape.table!.rowHeights[week + 1]! - height), `${at} week ${week}`).toBeLessThan(0.1));
				const day = [0, 1, 2, 3, 4, 5, 6].map((day) => shape.table!.cell(1, day).text).find((text) => text.text)!.runs[0]!.effective;
				expect([day.italic ?? false, day.trackingPercent ?? 100], `${at} first day`).toEqual([slant, tracking]);
			}
		}
	});
}

describe('gradients of designs', () => {
	// Second colour at the focus: at the end, at the start, or in the middle. Angles as Publisher stores them.
	it.each([
		[105, 5, [[2, 7, -135, 100], [3, 7, -45, 100], [1, 7, -45, undefined]]],
		[105, 9, [[7, 2, undefined, 100], [3, 7, undefined, undefined]]],
		[105, 20, [[7, 2, -90, undefined]]],
		[107, 31, [[1, 7, undefined, 4294967246]]],
		[106, 26, [[7, 2, -90, 100]]],
	] as const)('start where Publisher starts them: wizard %i design %i', (wizard, design, wanted) => {
		const document = create();
		add(document, wizard, design);
		const session = new PubSession(document.serialize());
		const all = (shapes: readonly PubShape[]): PubShape[] => shapes.flatMap((shape) => [shape, ...all(shape.children ?? [])]);
		const angle = (value: number | undefined): number | undefined => (value === undefined ? undefined : (value | 0) / 65536);
		const stored = all(read(document)).filter((shape) => shape.fill?.gradient).map(({ id }) => {
			const { shape } = session.shape(id);
			return [getProp(shape, 385)! & 0xff, getProp(shape, 387)! & 0xff, angle(getProp(shape, 395)), getProp(shape, 396)];
		});
		expect(stored.map((item) => JSON.stringify(item)).sort()).toEqual(wanted.map((item) => JSON.stringify(item)).sort());
	});
});

describe('the ground of designs with turned parts', () => {
	it.each([
		// Parts of the width and height of the whole object, as Publisher makes it in six sizes.
		[133, 2, [0, 0.00232, 1, 0.99768]], [133, 8, [0.00253, 0, 0.99747, 1]],
		[49, 3, [0, 0, 1, 0.98133]], [49, 4, [0, 0, 1, 0.98567]], [133, 1, [0, 0, 1, 1]],
	] as const)('is a part of the object: wizard %i design %i', (wizard, design, [left, top, wide, high]) => {
		const document = createPub();
		const other = document.pages[0]!.addDesignObject(wizard, { x: 40, y: 60, width: 400, height: 300 }, 1);
		if (design !== 1) other.setDesign(design);
		const object = document.pages[0]!.addDesignObject(wizard, { x: 40, y: 60, width: 400, height: 300 }, design);
		object.setDesign(1);
		object.setDesign(design);
		for (const shape of parsePub(document.serialize()).pages[0]!.shapes) {
			const ground = shape.children.find((child) => child.designPart?.tag === 1)!.frame;
			[ground.x - 40 - left * 400, ground.y - 60 - top * 300, ground.width - wide * 400, ground.height - high * 300].forEach((gap) => expect(Math.abs(gap)).toBeLessThan(0.02));
		}
	});
});

describe('designs of the gallery with pictures, tables and groups in them', () => {
	it.each(kinds)('draws wizard %i as Publisher does', (wizard) => {
		const list = designsOf(wizard);
		const groups: PubShape[] = [];
		// A few in each publication, as every edit reads the whole page.
		for (let start = 0; start < list.length; start += 6) {
			const document = create();
			for (const design of list.slice(start, start + 6)) add(document, wizard, design);
			groups.push(...read(document));
		}
		list.forEach((design, i) => {
			expect(groups[i]).toMatchObject({ type: 'group', design, designObject: { wizardId: wizard } });
			same(groups[i]!, expected.designs[wizard]![design]!, `design ${design}`);
		});
	});
	it.each(kinds.filter((wizard) => designsOf(wizard).length > 1))('draws wizard %i again in its other designs', (wizard) => {
		const list = designsOf(wizard);
		const pairs = list.map((to, i) => [list[(i + 1) % list.length]!, to] as const);
		const groups: PubShape[] = [];
		for (let start = 0; start < pairs.length; start += 6) {
			const document = create();
			for (const [from, to] of pairs.slice(start, start + 6)) add(document, wizard, from).setDesign(to, { pictures: picturesFor(wizard, to) });
			groups.push(...read(document));
		}
		pairs.forEach(([from, to], i) => {
			expect(groups[i]!.design).toBe(to);
			same(groups[i]!, expected.designs[wizard]![to]!, `design ${from} to ${to}`);
		});
	});
});

describe('what Publisher does with a gallery object later', () => {
	it('is prepared by a mark on tables, whose rows then stretch with the group', () => {
		const document = create();
		add(document, 106, 5);
		add(document, 77, 6);
		add(document, 106, 1).setDesign(19);
		document.pages[0]!.addTable({ ...frame, rows: 2, columns: 2 });
		const bytes = document.serialize();
		const session = new PubSession(bytes);
		const tables = parsePub(bytes).pages[0]!.shapes.flatMap((shape) => (shape.type === 'group' ? inside(shape).map(([part]) => part) : [shape])).filter((shape) => shape.type === 'table');
		expect(tables.map(({ id }) => session.fields(id).some((field) => field.id === SHAPE.fixedRows))).toEqual([true, true, true, false]);
	});
	it.each([[107, 6, 1339, 10], [133, 1, 1857, 8], [133, 2, 1857, 8], [134, 11, 1854, 8], [136, 22, 1862, 8]])('starts from the full size of letters that shrink: %i design %i', (wizard, design, tag, size) => {
		const document = create();
		add(document, wizard, design);
		const text = inside(read(document)[0]!).map(([shape]) => shape).find((shape) => shape.designPart?.tag === tag)!;
		expect(text.textFit).toBe('shrink');
		expect(text.text!.runs[0]!.effective.fontSizePoints).toBe(size);
	});
});

describe('pictures of the gallery', () => {
	it('are asked for by name, and nothing is drawn without them', () => {
		const document = create();
		const page = document.pages[0]!;
		expect(pubDesignPictureNames(103, 2)).toEqual({ needed: ['WB01843_.GIF'], examples: [] });
		expect(pubDesignPictureNames(68, 1).examples).toHaveLength(2);
		expect(pubDesignPictureNames(4, 1)).toEqual({ needed: [], examples: ['DD01630_.WMF'] });
		expect(() => page.addDesignObject(103, frame, 2)).toThrow(/not part of this library.*WB01843_\.GIF/u);
		const quote = page.addDesignObject(103, frame, 1);
		expect(() => quote.setDesign(2)).toThrow(/WB01843_\.GIF/u);
		expect(page.shapes).toHaveLength(1);
		expect(page.shapes[0]!.design).toBe(1);
		expect(() => page.addDesignObject(103, frame, 2, { pictures: { 'WB01843_.GIF': 'x' as unknown as Uint8Array } })).toThrow(UnsupportedOle2EditError);
	});
	it('come from a publication that has the design, in any case of letters', () => {
		const document = create();
		document.pages[0]!.addDesignObject(103, frame, 2, { pictures: { 'wb01843_.gif': PIXEL } });
		const pictures = parsePub(document.serialize()).designPictures();
		expect(Object.keys(pictures)).toEqual(['WB01843_.GIF']);
		const other = create();
		other.pages[0]!.addDesignObject(103, frame, 1).setDesign(2, { pictures });
		expect(Object.keys(parsePub(other.serialize()).designPictures())).toEqual(['WB01843_.GIF']);
		// The object has its picture itself, so it can be drawn again without one from the caller.
		other.pages[0]!.shapes[0]!.setDesign(2);
		expect(read(other)[0]!.design).toBe(2);
	});
	it('go with their design, and one of the user stays', () => {
		const document = create();
		const page = document.pages[0]!;
		for (let i = 0; i < 2; i++) add(document, 105, 9);
		const picture = (group: PubShape): PubShape | undefined => inside(group).map(([shape]) => shape).find((shape) => shape.type === 'picture');
		picture(page.shapes[1]!)!.replacePicture(PIXEL, { fileName: 'mine.png' });
		for (const { id } of page.shapes) page.shapes.find((shape) => shape.id === id)!.setDesign(10, { pictures: picturesFor(105, 10) });
		const files = read(document).map((group) => picture(group)?.picture?.fileName);
		expect(files[0]).toBe(pubDesignPictureNames(105, 10).needed[0]);
	});
	it('that are examples stay unless the next one is given', () => {
		const document = create();
		const page = document.pages[0]!;
		const names = [1, 2].map((design) => pubDesignPictureNames(102, design).examples[0]!);
		const needed = { ...picturesFor(102, 1), ...picturesFor(102, 2) };
		page.addDesignObject(102, frame, 1, { pictures: { ...needed, [names[0]!]: PIXEL } });
		const shown = (): string | undefined => inside(read(document)[0]!).map(([shape]) => shape.picture?.fileName ?? '').find((name) => names.includes(name));
		expect(shown()).toBe(names[0]);
		page.shapes[0]!.setDesign(2, { pictures: needed });
		expect(shown()).toBe(names[0]);
		page.shapes[0]!.setDesign(1, { pictures: needed });
		page.shapes[0]!.setDesign(2, { pictures: { ...needed, [names[1]!]: PIXEL } });
		expect(shown()).toBe(names[1]);
	});
	it('of the user keep their crop and their proportions', () => {
		const document = create();
		const page = document.pages[0]!;
		page.addDesignObject(4, frame, 1, { pictures: { 'DD01630_.WMF': PIXEL } });
		const logo = (): PubShape => page.shapes[0]!.children.find((shape) => shape.type === 'picture')!;
		expect(logo().picture!.fileName).toBe('DD01630_.WMF');
		logo().replacePicture(PIXEL, { fileName: 'mine.png' });
		logo().setCrop({ left: 0.1, top: 0.2 });
		const { width, height } = logo().frame;
		page.shapes[0]!.setDesign(2);
		expect(logo().crop.left).toBeCloseTo(0.1, 3);
		expect(logo().crop.top).toBeCloseTo(0.2, 3);
		expect(logo().frame.width / logo().frame.height).toBeCloseTo(width / height, 2);
	});
	it('leave places for samples empty', () => {
		const document = create();
		document.pages[0]!.addDesignObject(68, frame, 1);
		const [advert] = read(document);
		expect(inside(advert!).some(([shape]) => shape.type === 'picture')).toBe(false);
		expect(document.pages[0]!.shapes[0]!.design).toBe(1);
	});
});

describe('choices beside a design', () => {
	it('take the logo out of an advertisement and put it back', () => {
		const document = create();
		const page = document.pages[0]!;
		page.addDesignObject(68, frame, 2);
		const logos = (): number => read(document)[0]!.children.filter((shape) => shape.designObject?.wizardId === 4).length;
		expect(logos()).toBe(1);
		page.shapes[0]!.setDesignOptions([{ id: 8, value: 1 }]);
		expect(logos()).toBe(0);
		expect(read(document)[0]).toMatchObject({ design: 2 });
		expect(read(document)[0]!.designObject!.options).toContainEqual({ id: 8, value: 1 });
		page.shapes[0]!.setDesignOptions([{ id: 8, value: null }]);
		expect(logos()).toBe(1);
	});
	it('give a coupon a picture and take its border', () => {
		const document = create();
		const page = document.pages[0]!;
		const coupon = page.addDesignObject(60, frame, 1);
		const count = coupon.children.length;
		coupon.setDesignOptions([{ id: 24, value: 1 }]);
		expect(page.shapes[0]!.children.length).toBeGreaterThan(count);
		page.shapes[0]!.setDesignOptions([{ id: 902, value: 0 }]);
		const [found] = read(document);
		expect(found!.children.some((shape) => shape.borderArt)).toBe(false);
		expect(found!.designObject!.options.map(({ id }) => id)).toEqual([0, 20, 22, 23, 24]);
	});
	it('are refused where the result of Publisher is not known', () => {
		const page = create().pages[0]!;
		const coupon = page.addDesignObject(60, frame, 2);
		for (const choice of [{ id: 24, value: 1 }, { id: 22, value: 3 }, { id: 8, value: 1 }, { id: 902, value: 7 }]) expect(() => coupon.setDesignOptions([choice])).toThrow(UnsupportedOle2EditError);
		expect(page.shapes[0]!.designObject!.options.map(({ id }) => id)).toEqual([0, 20, 22, 23, 902]);
	});
});

describe('calendars of the gallery', () => {
	it('have sample texts for fields', () => {
		const document = create();
		document.pages[0]!.addDesignObject(77, frame, 1, { month });
		const title = read(document)[0]!.children.find((shape) => shape.type === 'textBox')!;
		expect(title.text!.fields.every(({ kind }) => kind === 'sample')).toBe(true);
		const old = parsePub(new Uint8Array(readFileSync(new URL('./fixtures/pub/calendar.pub', import.meta.url))));
		const texts = old.pages.flatMap((page) => page.shapes.flatMap((shape) => inside(shape))).flatMap(([shape]) => (shape.type === 'textBox' ? shape.text!.fields.map(({ kind, start, end }) => [kind, shape.text!.text.slice(start, end)]) : []));
		expect(texts).toContainEqual(['sample', 'December 2026']);
	});
	it('are made for a month, a language and a first weekday', () => {
		const document = create();
		document.pages[0]!.addDesignObject(77, frame, 1, { month: { year: 2027, month: 2 }, firstWeekday: 1, locale: 'de' });
		const [calendar] = read(document);
		const [title, days] = [calendar!.children.find((shape) => shape.type === 'textBox')!, calendar!.children.find((shape) => shape.type === 'table')!.table!];
		expect(title.text!.text).toBe('Februar 2027');
		expect(calendar!.designObject!.months).toEqual({ first: { year: 2027, month: 2 }, last: { year: 2027, month: 2 } });
		expect(days.rowCount).toBe(5);
		expect([0, 6].map((column) => days.cell(0, column).text.text)).toEqual(['Mo', 'So']);
		expect([days.cell(1, 0).text.text, days.cell(4, 6).text.text]).toEqual(['1', '28']);
	});
	it('keep month and days in another design, and go to another month after it', () => {
		const document = create();
		document.pages[0]!.addDesignObject(77, frame, 3, { month });
		document.pages[0]!.shapes[0]!.setDesign(20);
		document.pages[0]!.shapes[0]!.setCalendarMonth({ year: 2027, month: 1 });
		const [calendar] = read(document);
		expect(calendar!.design).toBe(20);
		expect(calendar!.children.find((shape) => shape.type === 'table')!.table!.cell(1, 5).text.text).toBe('1');
	});
	it('are refused without a month, and others with one', () => {
		const page = create().pages[0]!;
		expect(() => page.addDesignObject(77, frame, 1)).toThrow(UnsupportedOle2EditError);
		expect(() => page.addDesignObject(77, frame, 1, { month: { year: 2026, month: 13 } })).toThrow(UnsupportedOle2EditError);
		expect(() => page.addDesignObject(77, frame, 1, { month, firstWeekday: 7 })).toThrow(UnsupportedOle2EditError);
		expect(() => page.addDesignObject(35, frame, 1, { month })).toThrow(/designs 4 to 48/u);
		expect(() => page.addDesignObject(103, frame, 7)).toThrow(/none with this number/u);
		expect(() => page.addDesignObject(60, frame, 1, { month })).toThrow(UnsupportedOle2EditError);
	});
});

describe('drawing a gallery object again', () => {
	it('keeps shapes of the user, also in groups of the design, and does not bring back removed parts', () => {
		const document = create();
		const page = document.pages[0]!;
		add(document, 105, 5);
		const [own] = inside(page.shapes[0]!).find(([shape, depth]) => depth === 1 && shape.designPart!.tag === 556)!;
		own.setDesignPart(null);
		own.name = 'mine';
		const place = own.frame;
		page.shapes[0]!.children.find((shape) => shape.designPart?.tag === 1341)!.delete();
		page.shapes[0]!.setDesign(6);
		const [found] = read(document);
		const last = found!.children.at(-1)!;
		expect(last.name).toBe('mine');
		(['x', 'y', 'width', 'height'] as const).forEach((side) => expect(last.frame[side]).toBeCloseTo(place[side], 1));
		expect(page.shapes).toHaveLength(1);
		expect(found!.children.some((shape) => shape.designPart?.tag === 1341)).toBe(false);
	});
	it('lets the page wrap around parts as the new design says', () => {
		const [document, fresh] = [create(), create()];
		add(document, 107, 30);
		document.pages[0]!.shapes[0]!.setDesign(31, { pictures: picturesFor(107, 31) });
		add(fresh, 107, 31);
		const wraps = (from: PubDocument): unknown => inside(read(from)[0]!).map(([{ designPart, wrap }]) => [designPart, wrap]);
		expect(wraps(document)).toEqual(wraps(fresh));
	});
	it('leaves nothing of the old design behind after compact', () => {
		const document = create();
		add(document, 105, 5);
		for (const design of [6, 7, 8, 5]) document.pages[0]!.shapes[0]!.setDesign(design, { pictures: picturesFor(105, design) });
		document.compact();
		const fresh = create();
		add(fresh, 105, 5);
		expect(document.serialize().length).toBeLessThan(fresh.serialize().length * 1.1);
		same(read(document)[0]!, expected.designs[105]![5]!, 'after compact');
	});
	it('gives the same result twice, also after the file was opened again', () => {
		const document = create();
		add(document, 79, 1);
		document.pages[0]!.shapes[0]!.setDesign(5);
		const again = parsePub(document.serialize());
		again.pages[0]!.shapes[0]!.setDesign(5);
		const parts = (from: PubDocument): unknown => inside(read(from)[0]!).map(([{ designPart, frame: place }]) => [designPart, Math.round(place.x), Math.round(place.y), Math.round(place.width), Math.round(place.height)]);
		expect(parts(again)).toEqual(parts(document));
		const ids = inside(read(again)[0]!).map(([{ id }]) => id);
		expect(new Set(ids).size).toBe(ids.length);
	});
});
