/**
 * Drawing a Design Gallery object again for another design. Shapes that the new
 * design also has keep their text or picture and take its place and look; the
 * others go, and what is missing is drawn. Shapes without a part of the design
 * are the user's own and stay.
 *
 * @module pub/redraw-design
 */

import { calendarTexts, checkMonth, instanceOf, PART, type PubCalendarOptions } from './calendar.js';
import { DESIGNS } from './design-layouts.js';
import { CALENDARS, readDesignObject, setDesignObject, setDesignPart, type PubDesignObject, type PubMonth } from './design-objects.js';
import { checkPictures, collectPictures, fileOf, readPictures, type DesignPictures, type PubDesignPictures } from './design-pictures.js';
import type { DesignFrame, DesignLayouts, DesignPart, DesignRow } from './design-types.js';
import { drawRows, GROUND, isWhite, keyOf, placed, rowOf, wrapOf, type Drawing, type Row, type Space } from './draw-design.js';
import { deleteShape, group, moveToGroup } from './edit-shapes.js';
import { scaleGroup } from './geometry.js';
import type { PubFillChange, PubPage, PubRect, PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import type { PubTextMeasure } from './text-measure.js';

export interface PubDesignOptions {
	/** Widths of letters, to give texts the size that fits, as with `fitText`; otherwise they get one in proportion. */
	readonly measure?: PubTextMeasure;
	/** Pictures of the gallery that the design shows, by the names of their files, or your own under these names. */
	readonly pictures?: PubDesignPictures;
}
/** What a new object can also have. */
export interface PubNewDesignOptions extends PubDesignOptions, PubCalendarOptions {
	/** Month of a calendar, which needs one. */
	readonly month?: PubMonth;
	/** Weekday of the first column of a calendar: 0 for Sunday, 1 for Monday. */
	readonly firstWeekday?: number;
}
type Options = PubDesignObject['options'];
type Pair = readonly [id: number, value: number];

/** The part of the group that is the design, without shapes of the user. */
function around(frames: readonly PubRect[]): PubRect | undefined {
	if (!frames.length) return undefined;
	const [x, y] = [Math.min(...frames.map((frame) => frame.x)), Math.min(...frames.map((frame) => frame.y))];
	return { x, y, width: Math.max(...frames.map((frame) => frame.x + frame.width)) - x, height: Math.max(...frames.map((frame) => frame.y + frame.height)) - y };
}
const groundOf = (layouts: DesignLayouts, design: number): PubFillChange => (isWhite(layouts, design) ? { visible: true, type: 'solid', color: { rgb: 'FFFFFF' } } : { visible: false });
/** Turned parts of some designs stick out of the ground, so it is not the whole object. */
const ALL: DesignFrame = [0, 0, 1, 1];
const groundIn = ({ grounds }: DesignLayouts, design: number, { x, y, width, height }: PubRect): PubRect => {
	const [left, top, wide, high] = grounds?.[design] ?? ALL;
	return { x: x + left * width, y: y + top * height, width: wide * width, height: high * height };
};
const wholeOf = ({ grounds }: DesignLayouts, design: number, ground: PubRect): PubRect => {
	const [left, top, wide, high] = grounds?.[design] ?? ALL;
	const [width, height] = [ground.width / wide, ground.height / high];
	return { x: ground.x - left * width, y: ground.y - top * height, width, height };
};
function layoutsOf(wizardId: number, design: number): DesignLayouts {
	const layouts = DESIGNS.get(wizardId) ?? refusePub(`The designs of wizard ${wizardId} are not known`);
	const known = layouts.designs.flatMap((rows, i) => (rows ? [i + 1] : []));
	if (!Number.isInteger(design) || design < known[0]! || design > known.at(-1)!) refusePub(`This object has designs ${known[0]} to ${known.at(-1)}`);
	if (!layouts.designs[design - 1]) refusePub(`Design ${design} is not part of this library: the Design Gallery of Publisher has none with this number for wizard ${wizardId}`);
	return layouts;
}

/** Options that tell the designs of an object apart; the others are the choice of the user. */
const tellingIds = ({ options }: DesignLayouts): Set<number> => new Set(options.flatMap((list) => (list ?? []).map(([id]) => id)));
const optionsFor = (layouts: DesignLayouts, design: number, old: Options): { id: number; value: number }[] => {
	const ids = tellingIds(layouts);
	return [...old.filter((item) => !ids.has(item.id)), ...layouts.options[design - 1]!.map(([id, value]) => ({ id, value }))].sort((a, b) => a.id - b.id);
};
const has = (options: Options, [id, value]: Pair): boolean => options.some((item) => item.id === id && item.value === value);
/** Number of the design that the options name; undefined for a wizard that is not known. */
export function designOf(session: PubSession, handle: number): number | undefined {
	const object = readDesignObject(session, handle);
	const layouts = object && DESIGNS.get(object.wizardId);
	if (!layouts) return undefined;
	const ids = tellingIds(layouts);
	const own = object.options.filter((item) => ids.has(item.id));
	const index = layouts.options.findIndex((list) => list?.length === own.length && list.every((pair) => has(own, pair)));
	return index < 0 ? undefined : index + 1;
}

interface Layout {
	readonly size: readonly [width: number, height: number];
	readonly rows: readonly DesignRow[];
}
/** Choices beside the design that change how it is drawn. */
const choiceIds = ({ variants = [] }: DesignLayouts, design: number): Set<number> => new Set(variants.filter((item) => item.design === design).flatMap((item) => item.options.map(([id]) => id)));
/** The layout for the options an object has; undefined if it was not measured with them. */
function layoutFor(layouts: DesignLayouts, design: number, options: Options): Layout | undefined {
	const usual: Layout = { size: layouts.sizes[design - 1]!, rows: layouts.designs[design - 1]! };
	const ids = choiceIds(layouts, design);
	const own = options.filter((item) => item.value && ids.has(item.id));
	const matches = (list: readonly Pair[]): boolean => list.length === own.length && list.every((pair) => has(own, pair));
	return matches((layouts.beside ?? []).filter(([id]) => ids.has(id))) ? usual : layouts.variants?.find((item) => item.design === design && matches(item.options));
}

/** A shape that is a part of the design, or a gallery object in it such as a logo, which stays whole. */
interface Leaf {
	readonly shape: PubShape;
	readonly tag: number;
	readonly key: string;
	/** Keys of the groups around it and its own. */
	readonly path: string;
	/** How the old design draws it. */
	readonly look?: DesignPart;
}
interface Parts {
	readonly leaves: readonly Leaf[];
	/** What the user added, also in groups of the design. */
	readonly own: readonly PubShape[];
	readonly groups: readonly PubShape[];
}
const LOGO = 4;
/** Rounding of places that Publisher stretched, in points. */
const NEAR = 1.5;
function partsOf(shape: PubShape, rows: readonly DesignRow[], placeOf: (row: Row) => PubRect, base: number): Parts {
	const [leaves, own, groups]: [Leaf[], PubShape[], PubShape[]] = [[], [], []];
	const walk = (children: readonly PubShape[], old: readonly Row[], before: string): void => {
		for (const child of children) {
			const part = child.designPart;
			if (part?.tag === GROUND) continue;
			const instance = part && (part.instance >= base ? part.instance - base : part.instance);
			const isNear = (row: Row): boolean => {
				const [place, { frame }] = [placeOf(row), child];
				return !row.tag && (['x', 'y', 'width', 'height'] as const).every((side) => Math.abs(place[side] - frame[side]) < NEAR);
			};
			// The name of the business has no part: it is known by its place.
			const row = part ? old.find((item) => item.tag === part.tag && item.instance === instance) : child.type === 'textBox' ? old.find(isNear) : undefined;
			if (!part && !row) {
				own.push(child);
				continue;
			}
			const [tag, key] = part ? [part.tag, keyOf({ tag: part.tag, instance: instance! })] : [0, keyOf(row!)];
			const path = `${before}/${key}`;
			if (child.type === 'group' && child.designObject?.wizardId !== LOGO) {
				groups.push(child);
				walk(child.children, (row?.look.parts ?? []).map(rowOf), path);
			} else leaves.push({ shape: child, tag, key, path, ...(row ? { look: row.look } : {}) });
		}
	};
	walk(shape.children, rows.map(rowOf), '');
	return { leaves, own, groups };
}
/** Every part of a layout with the way to it. */
const pathsOf = (rows: readonly DesignRow[], before = ''): (readonly [path: string, row: Row])[] =>
	rows.map(rowOf).flatMap((row) => {
		const path = `${before}/${keyOf(row)}`;
		return [[path, row] as const, ...(row.look.parts ? pathsOf(row.look.parts, path) : [])];
	});
const lineOf = ({ line, sides, art, dash }: DesignPart): string => JSON.stringify([line, sides, art, dash]);
const hasLine = ({ line, sides, art }: DesignPart): boolean => line !== undefined || sides !== undefined || art !== undefined;
const fits = ({ form }: Row, { type, presetType }: PubShape): boolean => {
	if (form === 'picture') return true;
	const wanted = ({ text: 'textBox', design: 'group', control: 'formControl', line: 'line', table: 'table' } as const)[form];
	return wanted ? type === wanted : presetType === form;
};
/** Another picture of the gallery goes with its design; one of the user stays. An example stays unless the caller has the next one. */
function showsOther({ look }: Row, leaf: Leaf, pictures: DesignPictures): boolean {
	const shown = fileOf(leaf.shape.picture?.fileName ?? '');
	return look.picture !== undefined && (!look.picture.example || pictures.has(look.picture.file)) && shown !== look.picture.file && shown === leaf.look?.picture?.file;
}
/** Take a shape out of its groups and to the front of the page. */
function lift(session: PubSession, page: PubPage, shape: PubShape): void {
	while (shape.parentId !== undefined) moveToGroup(session, shape.id, undefined);
	shape.zOrder = page.shapes.length - 1;
}

/** Options for the design with the changes to the choices beside it. */
function chosen(layouts: DesignLayouts, design: number, old: Options, choices: readonly PubDesignChoice[]): { id: number; value: number }[] {
	const known = choiceIds(layouts, design);
	for (const item of choices) {
		if (!Number.isInteger(item?.id) || (item.value !== null && !Number.isInteger(item.value))) refusePub('Choices of a design are pairs of numbers');
		if (tellingIds(layouts).has(item.id)) refusePub(`Option ${item.id} is the design; use setDesign`);
		if (!known.has(item.id)) refusePub(`What option ${item.id} changes in design ${design} is not known: Publisher's automation makes no object with another choice`);
	}
	const ids = new Set(choices.map(({ id }) => id));
	const added = choices.flatMap(({ id, value }) => (value ? [{ id, value }] : []));
	return [...optionsFor(layouts, design, old).filter((item) => !ids.has(item.id)), ...added].sort((a, b) => a.id - b.id);
}
/** Give the group the scale of the design, which is what stretches a table in it. */
function stretch(session: PubSession, handle: number, { size, rows }: Layout, ground: PubRect): void {
	if (rows.some(([, form]) => form === 'table')) scaleGroup(session.shape(handle), ground.width / size[0], ground.height / size[1]);
}

export interface PubDesignChoice {
	readonly id: number;
	/** Null or 0 for no choice. */
	readonly value: number | null;
}
export interface Redraw {
	readonly design?: number;
	readonly choices?: readonly PubDesignChoice[];
	readonly options?: PubDesignOptions;
}
export function redrawDesign(session: PubSession, page: PubPage, shape: PubShape, { design: wanted, choices = [], options: { measure, pictures: given } = {} }: Redraw): void {
	const object = readDesignObject(session, shape.id) ?? refusePub('The group is not an object of the Design Gallery');
	const now = designOf(session, shape.id);
	const design = wanted ?? now ?? refusePub('This library does not know the design of the object');
	const layouts = layoutsOf(object.wizardId, design);
	if (shape.rotationDegrees || shape.flipHorizontal || shape.flipVertical) refusePub('A turned group must be turned back before it takes another design');
	if (shape.parentId !== undefined) refusePub('A design object inside a group cannot take another design');
	const months = CALENDARS.includes(object.wizardId) ? object.months : undefined;
	const base = months ? instanceOf(months.first) : 0;
	if (months && base !== instanceOf(months.last)) refusePub('A calendar of several months cannot take another design');

	const options = chosen(layouts, design, object.options, choices);
	const usual = (number: number): Layout => ({ size: layouts.sizes[number - 1]!, rows: layouts.designs[number - 1]! });
	const layout = layoutFor(layouts, design, options) ?? (choices.length ? refusePub(`Publisher's result for these options of design ${design} is not known`) : usual(design));
	const before = now === undefined ? undefined : (layoutFor(layouts, now, object.options) ?? usual(now));
	const pictures: DesignPictures = new Map([...Object.entries(collectPictures(session, [shape])), ...readPictures(given)]);
	checkPictures(layout.rows, pictures, design);

	const parted = shape.children.filter((child) => child.designPart && child.frame && !child.rotationDegrees);
	// Parts can stick out of the ground: lines to type in are as wide as whole letters.
	const back = shape.children.find((child) => child.designPart?.tag === GROUND)?.frame;
	const whole = (back && now !== undefined ? wholeOf(layouts, now, back) : back) ?? around(parted.map((child) => child.frame)) ?? shape.frame ?? refusePub('The group has no position');
	const spaceOf = ({ size: [width, height] }: Layout): Space => ({ from: { x: 0, y: 0, width, height }, to: whole });
	const old = partsOf(shape, before?.rows ?? [], (row) => placed(row, spaceOf(before!)), base);
	const had = pathsOf(before?.rows ?? []);
	const tags = new Set(old.leaves.map(({ tag }) => tag));
	/** A part that the old design had and the group has not was taken out by the user. */
	const isGone = (row: Row, path: string): boolean => had.some(([way, { tag }]) => way === path || (tag === row.tag && !tags.has(tag)));
	const used = new Set<number>();
	const take: Drawing['take'] = (row, path) => {
		const free = old.leaves.filter((leaf) => !used.has(leaf.shape.id));
		const alike = free.filter((leaf) => leaf.key === keyOf(row));
		const leaf = free.find((item) => item.path === path) ?? (alike.length === 1 ? alike[0] : undefined);
		if (!leaf) return ['text', 'table', 'design', 'picture'].includes(row.form) && isGone(row, path) ? null : undefined;
		if (!fits(row, leaf.shape) || showsOther(row, leaf, pictures)) return undefined;
		used.add(leaf.shape.id);
		// Text goes around a part as its design says, unless the user chose something else.
		const keepWrap = !leaf.look || leaf.shape.wrap !== wrapOf({ ...row, look: leaf.look });
		if (path !== `/${keyOf(row)}` || leaf.shape.parentId !== shape.id || (!keepWrap && leaf.shape.wrap !== wrapOf(row))) lift(session, page, leaf.shape);
		const { borderArt } = leaf.shape;
		// An edge that the user chose stays if both designs draw it alike.
		const isOwn = borderArt !== undefined && borderArt.name !== leaf.look?.art?.[0];
		return { shape: leaf.shape, keepLine: isOwn || (leaf.look !== undefined && hasLine(leaf.look) && lineOf(leaf.look) === lineOf(row.look)), keepWrap };
	};
	for (const item of old.own) if (item.parentId !== shape.id) lift(session, page, item);
	const scale = layouts.lettersStay ? 1 : Math.min(whole.width / layout.size[0], whole.height / layout.size[1]);
	const shapeAt = (id: number): PubShape => page.shapes.find((item) => item.id === id)!;
	const order = drawRows({ session, page, shapeAt, scale, pictures, base, take, ...(measure ? { measure } : {}) }, layout.rows, spaceOf(layout));
	const own = old.own.map((item) => item.id);
	const inside = new Set(shape.children.map((child) => child.id));
	for (const id of [...order, ...own]) if (!inside.has(id)) moveToGroup(session, id, shape.id);
	for (const item of [...old.groups, ...old.leaves.flatMap((leaf) => (used.has(leaf.shape.id) ? [] : [leaf.shape]))]) if (session.shapes.has(item.id)) deleteShape(session, item.id);
	// The ground stays behind, and what the user added in front.
	const behind = shape.children.filter((child) => child.designPart?.tag === GROUND);
	behind[0]?.setFrame(groundIn(layouts, design, whole));
	behind[0]?.setFill(groundOf(layouts, design));
	[...behind.map((child) => child.id), ...order, ...own].forEach((id, index) => (shape.children.find((child) => child.id === id)!.zOrder = index));
	stretch(session, shape.id, layout, whole);
	setDesignObject(session, shape.id, { ...object, options });
}

/** Draw a new object from the gallery. */
export function addDesign(session: PubSession, page: PubPage, wizardId: number, design: number, frame: PubRect, given: PubNewDesignOptions = {}): number {
	const layouts = layoutsOf(wizardId, design);
	const { measure, month, firstWeekday = 0, ...texts } = given;
	const isCalendar = CALENDARS.includes(wizardId);
	if (isCalendar) checkMonth(month);
	else if (month !== undefined) refusePub('Only a calendar has a month');
	const calendar = isCalendar ? calendarTexts(month!, texts, firstWeekday) : undefined;
	const pictures = readPictures(given.pictures);
	const layout: Layout = { size: layouts.sizes[design - 1]!, rows: layouts.designs[design - 1]! };
	const [width, height] = layout.size;
	checkPictures(layout.rows, pictures, design);
	const ground = page.addShape('rectangle', groundIn(layouts, design, frame));
	ground.setFill(groundOf(layouts, design));
	ground.setLine({ visible: false });
	ground.wrap = 'none';
	setDesignPart(session, ground.id, { tag: GROUND });
	const drawing: Drawing = {
		session, page, pictures,
		shapeAt: (id) => page.shapes.find((item) => item.id === id)!,
		scale: layouts.lettersStay ? 1 : Math.min(frame.width / width, frame.height / height),
		base: calendar ? instanceOf(month!) : 0,
		...(calendar ? { texts: { [PART.title]: calendar.title }, days: calendar.days } : {}),
		...(measure ? { measure } : {}),
	};
	const shapes = drawRows(drawing, layout.rows, { from: { x: 0, y: 0, width, height }, to: frame });
	const handle = group(session, [ground.id, ...shapes]);
	stretch(session, handle, layout, frame);
	const beside = (layouts.beside ?? []).map(([id, value]) => ({ id, value }));
	setDesignObject(session, handle, { wizardId, options: optionsFor(layouts, design, [{ id: 0, value: 1 }, ...beside]), ...(calendar ? { months: { first: month!, last: month! } } : {}) });
	return handle;
}
