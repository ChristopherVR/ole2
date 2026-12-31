/**
 * Drawing the parts of Design Gallery objects from their layouts: shapes, texts,
 * lines, pictures that the caller supplies, tables, form controls and groups.
 *
 * @module pub/draw-design
 */

import { colorRef } from '../ppt/edit/shape-colors.js';
import { PROP, setProps } from '../ppt/edit/shape-props.js';
import { inkOf, linkMixed } from './design-colors.js';
import { DESIGNS } from './design-layouts.js';
import { ensureLineArt } from './design-line-art.js';
import { setDesignObject, setDesignPart } from './design-objects.js';
import { fileOf, type DesignPictures } from './design-pictures.js';
import { dressTable, tableTexts } from './design-tables.js';
import { dressText } from './design-text.js';
import type { DesignFrame, DesignLine, DesignPart, DesignRow } from './design-types.js';
import { group } from './edit-shapes.js';
import { isSideways } from './geometry.js';
import type { PubFillChange, PubPage, PubRect, PubShape, PubWrap } from './model.js';
import type { PubSession } from './session.js';
import type { PubTextMeasure } from './text-measure.js';

export interface Drawing {
	readonly session: PubSession;
	readonly page: PubPage;
	readonly shapeAt: (id: number) => PubShape;
	/** How much letters grow with the object. */
	readonly scale: number;
	readonly pictures: DesignPictures;
	readonly measure?: PubTextMeasure;
	/** What the number of every part counts from: calendars have one for each month. */
	readonly base: number;
	/** Texts that depend on the month of a calendar, by tag; tables by row. */
	readonly texts?: { readonly [tag: number]: string };
	readonly days?: readonly (readonly string[])[];
	/** The shape that already is this part, or null for one that is to be left out. */
	readonly take?: (row: Row, path: string) => { readonly shape: PubShape; readonly keepLine: boolean; readonly keepWrap?: boolean } | null | undefined;
}
export interface Row {
	readonly tag: number;
	readonly instance: number;
	readonly form: string;
	readonly frame: DesignFrame;
	readonly look: DesignPart;
}
export const rowOf = ([part, form, frame, look = {}]: DesignRow): Row => ({ tag: typeof part === 'number' ? part : part[0], instance: typeof part === 'number' ? 0 : part[1], form, frame, look });
export const keyOf = ({ tag, instance }: { readonly tag: number; readonly instance: number }): string => `${tag}.${instance}`;

/** A place in the layout, and where it is on the page. */
export interface Space {
	readonly from: PubRect;
	readonly to: PubRect;
}
export const rectOf = ([x, y, width, height]: DesignFrame): PubRect => ({ x, y, width, height });
type Size = Pick<PubRect, 'width' | 'height'>;
/** Whole letters or lines of so many pixels, and the edge around them. */
const whole = (points: number, step: number, edge: number, least: number): number => (Math.max(least, Math.round((points / PIXEL - edge) / step)) * step + edge) * PIXEL;
const PIXEL = 0.75;
/** Marks keep their size, a line to type in its height; buttons do so too and take any width. */
const CONTROL_SIZES: Readonly<Record<string, (place: Size, usual: Size) => Size>> = {
	checkBox: (_place, usual) => usual,
	optionButton: (_place, usual) => usual,
	textBox: ({ width }, { height }) => ({ width: whole(width, 7, 3, 4), height }),
	textArea: ({ width, height }) => ({ width: whole(width, 8, 6, 4), height: whole(height, 15, 11, 1) }),
	listBox: (place) => place,
};
/** The place of a part in a group of another size. A part on its side is stretched as it is seen. */
export function placed({ frame: [x, y, width, height], look, form }: Row, { from, to }: Space): PubRect {
	// Two lines side by side make a group without a height.
	const [across, down] = [from.width ? to.width / from.width : 1, from.height ? to.height / from.height : 1];
	const aside = isSideways(look.turn ?? 0);
	const size = { width: width * (aside ? down : across), height: height * (aside ? across : down) };
	const place = { x: to.x + (x + width / 2 - from.x) * across - size.width / 2, y: to.y + (y + height / 2 - from.y) * down - size.height / 2, ...size };
	if (form !== 'control') return place;
	// Controls have the size a browser gives them and stay at the lower right of their place.
	const shown = CONTROL_SIZES[look.control!.type]?.(place, { width, height }) ?? { width: place.width, height };
	return { x: place.x + place.width - shown.width, y: place.y + place.height - shown.height, ...shown };
}
const EMU = 12700;
const emuOf = ({ x, y, width, height }: PubRect): PubRect => ({ x: Math.round(x * EMU), y: Math.round(y * EMU), width: Math.round(width * EMU), height: Math.round(height * EMU) });
/** A picture fills its place without being stretched. */
export function fitted(place: PubRect, { width, height }: PubRect): PubRect {
	const [across, down] = [place.width / width, place.height / height];
	// Rounding is not worth an edge.
	if (Math.abs(across / down - 1) < 0.03) return place;
	const scale = Math.min(across, down);
	const [wide, high] = [width * scale, height * scale];
	return { x: place.x + (place.width - wide) / 2, y: place.y + (place.height - high) / 2, width: wide, height: high };
}

function create(drawing: Drawing, { tag, form, look }: Row, frame: PubRect): PubShape {
	const { page, pictures } = drawing;
	if (form === 'line') return page.addLine({ x: frame.x, y: frame.y }, { x: frame.x + frame.width, y: frame.y + frame.height });
	if (form === 'text') return page.addTextBox(frame, drawing.texts?.[tag] ?? look.text!.sample);
	if (form === 'control') {
		const { type, ...change } = look.control!;
		return page.addFormControl(type, frame, change);
	}
	if (form === 'table') {
		const texts = drawing.days ?? tableTexts(look.table!);
		// It gets the size of the design first; the frame follows when the table is dressed.
		return page.addTable({ ...frame, width: Math.max(frame.width, 100), height: Math.max(frame.height, 100), rows: texts.length, columns: texts[0]!.length, texts });
	}
	if (form !== 'picture') return page.addShape(form, frame);
	const data = look.picture && pictures.get(look.picture.file);
	// The place of a picture stays empty: the ones of the gallery are not ours.
	return data ? page.addPicture(data, { ...frame, fileName: look.picture!.file }) : page.addShape('rectangle', frame);
}

function fillOf(session: PubSession, { fill, gradient }: DesignPart): PubFillChange {
	if (gradient) {
		const [angle, ...stops] = gradient;
		return { visible: true, gradient: { ...(angle === 'shape' ? { shape: angle, center: { x: 0.5, y: 0.5 } } : { shape: 'linear', angle }), stops: stops.map(([position, color]) => ({ position, color: inkOf(session, color) })) } };
	}
	return fill === undefined ? { visible: false } : { visible: true, type: 'solid', color: inkOf(session, fill) };
}
/** Whether a shape shows the picture of the design, and not one of the user. */
const showsOwn = ({ picture }: PubShape, look: DesignPart): boolean => look.picture !== undefined && fileOf(picture?.fileName ?? '') === look.picture.file;
function dressPicture(session: PubSession, shape: PubShape, look: DesignPart): void {
	const { picture } = look;
	if (!picture || !showsOwn(shape, look)) return;
	const { crop: [left, top, right, bottom] = [0, 0, 0, 0], recolor, gray = false } = picture;
	shape.setCrop({ left, top, right, bottom });
	shape.setPictureFormat({ colorMode: gray ? 'grayscale' : 'automatic', recolor: recolor === undefined ? null : { color: inkOf(session, recolor) } });
}
type Edge = { readonly widthPoints: number; readonly color: ReturnType<typeof inkOf> } | null;
const edge = (session: PubSession, line: DesignLine | null): Edge => line && { widthPoints: line[0], color: inkOf(session, line[1]) };
function dressLine(session: PubSession, shape: PubShape, { line, dash, sides, art }: DesignPart): void {
	if (sides) {
		const [left, top, right, bottom] = sides.map((side) => edge(session, side)) as [Edge, Edge, Edge, Edge];
		shape.setLine({ visible: false });
		return shape.setSideLines({ left, top, right, bottom });
	}
	if (art) {
		const [name, widthPoints, color] = art;
		ensureLineArt(session, name);
		return shape.setBorderArt({ name, widthPoints, ...(color === undefined ? {} : { color: inkOf(session, color) }) });
	}
	shape.setLine(line ? { visible: true, widthPoints: line[0], color: inkOf(session, line[1]), dash: dash ?? 'solid' } : { visible: false });
}
/** Tells that a gradient has a list of colours. */
const SHADE_TYPE = 412;
/** Store a gradient from the end that Publisher stores it from. Both look the same, but other programs and later edits see which it is. */
function startGradient(session: PubSession, shape: PubShape, [angle, first, ...others]: NonNullable<DesignPart['gradient']>): void {
	if (angle === 'shape' || !first) return;
	const turn = (450 - angle) % 360;
	const [front, back] = [first[1], others[0]![1]].map((color) => colorRef(inkOf(session, color)));
	setProps(session.shape(shape.id).shape, new Map([
		[PROP.fillColor, front], [PROP.fillBackColor, back], [PROP.fillStops, undefined], [SHADE_TYPE, undefined],
		// The second colour lies at the focus: at the end, at the start, or between two ends of the other colour.
		[PROP.fillFocus, first[0] === 0 ? 100 : first[0] === 1 ? undefined : (-100 * first[0]) >>> 0],
		[PROP.fillAngle, turn ? Math.round((turn > 180 ? turn - 360 : turn) * 65536) : undefined],
	]));
}
export function dress({ session, scale }: Drawing, shape: PubShape, { form, look }: Row, keepLine = false): void {
	if (form !== 'line') shape.setFill(fillOf(session, look));
	if (look.gradient) startGradient(session, shape, look.gradient);
	if (!keepLine) {
		if (shape.borderArt) shape.setBorderArt(null);
		dressLine(session, shape, look);
	}
	const [first, last] = look.gradient ? [look.gradient[1][1], look.gradient[2][1]] : [look.fill, undefined];
	linkMixed(session.shape(shape.id).shape, { fill: first, back: last, ...(keepLine || look.art || look.sides ? {} : { line: look.line?.[1] }) });
	if (look.adjust) shape.setAdjustments(look.adjust);
	shape.flipVertical = look.flip ?? false;
	shape.flipHorizontal = look.mirror ?? false;
	if (form === 'picture') dressPicture(session, shape, look);
	if (look.link) shape.setLink({ page: look.link });
	if (look.text && shape.text) dressText(session, shape, look.text, scale);
}

/** Layout of a gallery object that is part of another one. */
function partsOf([wizardId, design]: NonNullable<DesignPart['design']>): { rows: readonly DesignRow[]; size: readonly [number, number]; white: boolean } {
	const layouts = DESIGNS.get(wizardId)!;
	return { rows: layouts.designs[design - 1]!, size: layouts.sizes[design - 1]!, white: isWhite(layouts, design) };
}
export const isWhite = ({ white }: { readonly white?: readonly number[] | 'all' }, design: number): boolean => white === 'all' || (white?.includes(design) ?? false);
/** The invisible or white rectangle behind every design. */
export const GROUND = 1;

/** Texts of several lines: stories, descriptions, lists of points and places. */
const HYPHENATED: ReadonlySet<number> = new Set([488, 685, 701, 1339]);
/** How the text of the page goes around a part. */
export const wrapOf = ({ form, look }: Row): PubWrap => look.wrap ?? (form === 'line' ? 'none' : ['text', 'picture', 'table'].includes(form) ? 'square' : 'through');
function drawLeaf(drawing: Drawing, row: Row, space: Space, path: string): number | undefined {
	const { session, measure } = drawing;
	const place = placed(row, space);
	const taken = drawing.take?.(row, path);
	if (taken === null) return undefined;
	let shape = taken?.shape;
	if (shape) {
		if (row.form !== 'control' && !taken?.keepWrap && shape.wrap !== wrapOf(row)) shape.wrap = wrapOf(row);
		if (row.form !== 'picture') shape.rotationDegrees = 0;
		if (row.form === 'table') dressTable(session, shape, row.look.table!, emuOf(place));
		else shape.setFrame(row.form === 'picture' && shape.picture && !showsOwn(shape, row.look) ? fitted(place, shape.frame) : place);
	} else {
		shape = create(drawing, row, place);
		if (row.form !== 'control') shape.wrap = wrapOf(row);
		if (row.form === 'text') shape.hyphenation = HYPHENATED.has(row.tag);
		if (row.form === 'table') dressTable(session, shape, row.look.table!, emuOf(place));
		if (row.tag) setDesignPart(session, shape.id, { tag: row.tag, instance: row.instance + (row.tag === GROUND ? 0 : drawing.base) });
	}
	if (row.form !== 'control' && row.form !== 'table') dress(drawing, shape, row, taken?.keepLine);
	if (row.look.turn) shape.rotationDegrees = row.look.turn;
	if (measure && row.look.text && shape.text?.text) shape.fitText(measure);
	return shape.id;
}
function drawGroup(drawing: Drawing, row: Row, space: Space, path: string): number | undefined {
	const { session } = drawing;
	const { look } = row;
	const inner = look.design ? partsOf(look.design) : undefined;
	const taken = inner && drawing.take?.(row, path);
	const place = placed(row, space);
	if (taken) {
		taken.shape.setFrame(place);
		return taken.shape.id;
	}
	const from = inner ? { x: 0, y: 0, width: inner.size[0], height: inner.size[1] } : rectOf(row.frame);
	const ground: readonly DesignRow[] = inner ? [[GROUND, 'rectangle', [0, 0, ...inner.size], { wrap: 'none', ...(inner.white ? { fill: 'FFFFFF' } : {}) }]] : [];
	const ids = drawRows(inner ? { ...drawing, base: 0, scale: drawing.scale * Math.min(row.frame[2] / inner.size[0], row.frame[3] / inner.size[1]) } : look.wizard ? { ...drawing, base: 0 } : drawing, [...ground, ...(inner?.rows ?? look.parts!)], { from, to: place }, path);
	if (ids.length < 2) return ids[0];
	const handle = group(session, ids);
	if (row.tag) setDesignPart(session, handle, { tag: row.tag, instance: row.instance + drawing.base });
	const wizard = look.design ? [look.design[0], ...DESIGNS.get(look.design[0])!.options[look.design[1] - 1]!] as const : look.wizard;
	if (wizard) {
		const [wizardId, ...options] = wizard;
		setDesignObject(session, handle, { wizardId, options: [{ id: 0, value: 1 }, ...options.map(([id, value]) => ({ id, value }))] });
	}
	if (look.turn) drawing.shapeAt(handle).rotationDegrees = look.turn;
	return handle;
}
/** Draw parts from back to front; the result has the outermost shapes in that order. */
export function drawRows(drawing: Drawing, rows: readonly DesignRow[], space: Space, path = ''): number[] {
	return rows.flatMap((item) => {
		const row = rowOf(item);
		const own = `${path}/${keyOf(row)}`;
		return (row.form === 'group' || row.form === 'design' ? drawGroup : drawLeaf)(drawing, row, space, own) ?? [];
	});
}
