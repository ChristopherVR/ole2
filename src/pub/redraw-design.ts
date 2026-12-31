/**
 * Drawing a Design Gallery object again for another design. Shapes that the new
 * design also has keep their text or picture and take its place and look; the
 * others go, and what is missing is drawn. Shapes without a part of the design
 * are the user's own and stay.
 *
 * @module pub/redraw-design
 */

import { inkOf, linkMixed } from './design-colors.js';
import { DESIGNS, type DesignLayouts, type DesignRow } from './design-layouts.js';
import { readDesignObject, setDesignObject, setDesignPart } from './design-objects.js';
import { deleteShape, group, moveToGroup } from './edit-shapes.js';
import { isSideways } from './geometry.js';
import type { PubFillChange, PubPage, PubRect, PubShape } from './model.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import type { PubTextMeasure } from './text-measure.js';

/** The invisible or white rectangle behind every design. */
const GROUND = 1;
type Row = { readonly tag: number; readonly instance: number; readonly form: string; readonly frame: DesignRow[2]; readonly look: NonNullable<DesignRow[3]> };
const rowOf = ([part, form, frame, look = {}]: DesignRow): Row => ({ tag: typeof part === 'number' ? part : part[0], instance: typeof part === 'number' ? 0 : part[1], form, frame, look });

/** The place of a part in a group of another size. A part on its side is stretched as it is seen. */
function placed({ frame: [x, y, width, height], look }: Row, [wide, high]: readonly [number, number], ground: PubRect): PubRect {
	const [across, down] = [ground.width / wide, ground.height / high];
	const aside = isSideways(look.turn ?? 0);
	const size = { width: width * (aside ? down : across), height: height * (aside ? across : down) };
	return { x: ground.x + (x + width / 2) * across - size.width / 2, y: ground.y + (y + height / 2) * down - size.height / 2, ...size };
}
/** A picture fills its place without being stretched. */
function fitted(place: PubRect, { width, height }: PubRect): PubRect {
	const [across, down] = [place.width / width, place.height / height];
	// Rounding is not worth an edge.
	if (Math.abs(across / down - 1) < 0.03) return place;
	const scale = Math.min(across, down);
	const [wide, high] = [width * scale, height * scale];
	return { x: place.x + (place.width - wide) / 2, y: place.y + (place.height - high) / 2, width: wide, height: high };
}
/** The part of the group that is the design, without shapes of the user. */
function around(frames: readonly PubRect[]): PubRect | undefined {
	if (!frames.length) return undefined;
	const [x, y] = [Math.min(...frames.map((frame) => frame.x)), Math.min(...frames.map((frame) => frame.y))];
	return { x, y, width: Math.max(...frames.map((frame) => frame.x + frame.width)) - x, height: Math.max(...frames.map((frame) => frame.y + frame.height)) - y };
}
function draw(session: PubSession, page: PubPage, row: Row, frame: PubRect, scale: number): PubShape {
	if (row.form === 'line') {
		const line = page.addLine({ x: frame.x, y: frame.y }, { x: frame.x + frame.width, y: frame.y + frame.height });
		line.wrap = 'none';
		return line;
	}
	const [isText, isPicture] = [row.form === 'text', row.form === 'picture'];
	// The picture of a new object is an empty place: the ones of the gallery are not ours.
	const shape = isText ? page.addTextBox(frame, row.look.text!.sample) : page.addShape(isPicture ? 'rectangle' : row.form, frame);
	shape.wrap = row.look.wrap ?? (isText || isPicture ? 'square' : 'through');
	if (!isText) return shape;
	dress(session, shape, row, scale);
	return shape;
}
/** What the letters of a design are unless it says otherwise. */
const LETTERS = { bold: false, italic: false, allCaps: false, smallCaps: false, color: { scheme: 0 }, trackingPercent: 100, kerningPoints: 0 } as const;
const LINES = { alignment: 'left', spaceBeforePoints: null, spaceAfterPoints: null, lineSpacing: null, firstLineIndentPoints: null, leftIndentPoints: null, list: null, tabs: null } as const;
function fillOf(session: PubSession, { fill, gradient }: Row['look']): PubFillChange {
	if (gradient) {
		const [angle, ...stops] = gradient;
		return { visible: true, gradient: { shape: 'linear', angle, stops: stops.map(([position, color]) => ({ position, color: inkOf(session, color) })) } };
	}
	return fill === undefined ? { visible: false } : { visible: true, type: 'solid', color: inkOf(session, fill) };
}
function dress(session: PubSession, shape: PubShape, { form, look }: Row, scale: number, keepLine = false): void {
	if (form !== 'line') shape.setFill(fillOf(session, look));
	const ownLine = keepLine || shape.borderArt !== undefined;
	if (!ownLine) shape.setLine(look.line ? { visible: true, widthPoints: look.line[0], color: inkOf(session, look.line[1]) } : { visible: false });
	const [first, last] = look.gradient?.length === 3 ? [look.gradient[1][1], look.gradient[2][1]] : [look.fill, undefined];
	linkMixed(session, shape.id, { fill: first, back: last, ...(ownLine ? {} : { line: look.line?.[1] }) });
	if (look.adjust) shape.setAdjustments(look.adjust);
	shape.flipVertical = look.flip ?? false;
	shape.flipHorizontal = look.mirror ?? false;
	if (!look.text || !shape.text) return;
	const { font, align = 'left', margins, fit = 'bestFit', paragraph, rest, anchor = 'top', vertical = false } = look.text;
	const [left, top, right, bottom] = margins;
	shape.setMargins({ left, top, right, bottom });
	shape.textFit = fit;
	shape.verticalAlignment = anchor;
	shape.verticalText = vertical;
	const size = Math.max(1, Math.round((font.fontSizePoints ?? 10) * scale * 10) / 10);
	shape.text.format({ ...LETTERS, ...font, fontSizePoints: size });
	shape.text.formatParagraphs({ ...LINES, alignment: align, ...paragraph });
	const next = shape.text.text.indexOf('\r') + 1;
	if (!rest || !next) return;
	const range = { start: next, end: shape.text.text.length };
	shape.text.format({ ...LETTERS, ...rest.font }, range);
	shape.text.formatParagraphs({ ...LINES, ...rest.paragraph }, range);
}

const groundOf = ({ white }: DesignLayouts, design: number): PubFillChange => (white?.includes(design) ? { visible: true, type: 'solid', color: { rgb: 'FFFFFF' } } : { visible: false });
function layoutsOf(wizardId: number, design: number): DesignLayouts {
	const layouts = DESIGNS.get(wizardId) ?? refusePub(`The designs of wizard ${wizardId} are not known`);
	if (!Number.isInteger(design) || design < 1 || design > layouts.designs.length) refusePub(`This object has designs 1 to ${layouts.designs.length}`);
	if (!layouts.designs[design - 1]) refusePub(`Design ${design} is not part of this library: it has pictures or drawings of the Design Gallery, or Publisher's automation does not make it`);
	return layouts;
}
type Options = readonly { readonly id: number; readonly value: number }[];
/** Options that tell the designs of an object apart; the others are the choice of the user. */
const tellingIds = ({ options }: DesignLayouts): Set<number> => new Set(options.flatMap((list) => list.map(([id]) => id)));
const optionsFor = (layouts: DesignLayouts, design: number, old: Options): { id: number; value: number }[] => {
	const ids = tellingIds(layouts);
	return [...old.filter((item) => !ids.has(item.id)), ...layouts.options[design - 1]!.map(([id, value]) => ({ id, value }))].sort((a, b) => a.id - b.id);
};
/** Number of the design that the options name; undefined for a wizard that is not known. */
export function designOf(session: PubSession, handle: number): number | undefined {
	const object = readDesignObject(session, handle);
	const layouts = object && DESIGNS.get(object.wizardId);
	if (!layouts) return undefined;
	const ids = tellingIds(layouts);
	const own = object.options.filter((item) => ids.has(item.id));
	const index = layouts.options.findIndex((list) => list.length === own.length && list.every(([id, value]) => own.some((item) => item.id === id && item.value === value)));
	return index < 0 ? undefined : index + 1;
}

export function redrawDesign(session: PubSession, page: PubPage, shape: PubShape, design: number, measure?: PubTextMeasure): void {
	const object = readDesignObject(session, shape.id) ?? refusePub('The group is not an object of the Design Gallery');
	const layouts = layoutsOf(object.wizardId, design);
	if (shape.rotationDegrees || shape.flipHorizontal || shape.flipVertical) refusePub('A turned group must be turned back before it takes another design');
	if (shape.parentId !== undefined) refusePub('A design object inside a group cannot take another design');
	const parts = shape.children.map((child) => ({ child, part: child.designPart }));
	const ground = around(parts.flatMap(({ child, part }) => (part && child.frame && !child.rotationDegrees ? [child.frame] : []))) ?? shape.frame ?? refusePub('The group has no position');
	const now = designOf(session, shape.id);
	const old = ((now === undefined ? undefined : layouts.designs[now - 1]) ?? []).map(rowOf);
	const before = new Set(old.map(({ tag }) => tag));
	/** Both designs draw the line of the part alike, so a border the user chose stays. */
	const sameLine = (row: Row): boolean => old.some(({ tag, instance, look }) => tag === row.tag && instance === row.instance && look.line !== undefined && JSON.stringify(look.line) === JSON.stringify(row.look.line));
	const size = layouts.sizes[design - 1]!;
	const scale = layouts.lettersStay ? 1 : Math.min(ground.width / size[0], ground.height / size[1]);
	const behind = parts.find(({ part }) => part?.tag === GROUND)?.child;
	behind?.setFrame(ground);
	behind?.setFill(groundOf(layouts, design));
	const used = new Set<number>();
	const order: number[] = [];
	for (const row of layouts.designs[design - 1]!.map(rowOf)) {
		const place = placed(row, size, ground);
		let found = parts.find(({ child, part }) => !used.has(child.id) && part?.tag === row.tag && part.instance === row.instance)?.child;
		// A part that the old design had and the group has not was taken out by the user.
		if (!found && (row.form === 'picture' || (before.has(row.tag) && row.form === 'text'))) continue;
		if (found && row.form === 'picture') {
			found.setFrame(found.picture && found.frame ? fitted(place, found.frame) : place);
		} else if (found && (row.form === 'line' || row.form === 'text' || found.presetType === row.form)) {
			found.rotationDegrees = 0;
			found.setFrame(place);
			dress(session, found, row, scale, sameLine(row));
			if (measure && row.look.text && found.text?.text) found.fitText(measure);
		} else {
			found = draw(session, page, row, place, scale);
			if (row.form !== 'text') dress(session, found, row, scale);
			moveToGroup(session, found.id, shape.id);
			setDesignPart(session, found.id, { tag: row.tag, instance: row.instance });
		}
		if (row.look.turn) found.rotationDegrees = row.look.turn;
		used.add(found.id);
		order.push(found.id);
	}
	for (const { child, part } of parts) if (part && part.tag !== GROUND && !used.has(child.id)) deleteShape(session, child.id);
	// The ground stays behind, and what the user added in front.
	const own = parts.filter(({ child, part }) => !part && !used.has(child.id)).map(({ child }) => child.id);
	const first = shape.children.filter((child) => child.designPart?.tag === GROUND).map((child) => child.id);
	[...first, ...order, ...own].forEach((id, index) => (shape.children.find((child) => child.id === id)!.zOrder = index));
	setDesignObject(session, shape.id, { ...object, options: optionsFor(layouts, design, object.options) });
}

/** Draw a new object from the gallery. */
export function addDesign(session: PubSession, page: PubPage, wizardId: number, design: number, frame: PubRect): number {
	const layouts = layoutsOf(wizardId, design);
	const size = layouts.sizes[design - 1]!;
	const scale = layouts.lettersStay ? 1 : Math.min(frame.width / size[0], frame.height / size[1]);
	const ground = page.addShape('rectangle', frame);
	ground.setFill(groundOf(layouts, design));
	ground.setLine({ visible: false });
	ground.wrap = 'none';
	setDesignPart(session, ground.id, { tag: GROUND });
	const shapes = layouts.designs[design - 1]!.map(rowOf).map((row) => {
		const shape = draw(session, page, row, placed(row, size, frame), scale);
		if (row.form !== 'text') dress(session, shape, row, scale);
		if (row.look.turn) shape.rotationDegrees = row.look.turn;
		setDesignPart(session, shape.id, { tag: row.tag, instance: row.instance });
		return shape;
	});
	const handle = group(session, [ground, ...shapes].map((shape) => shape.id));
	setDesignObject(session, handle, { wizardId, options: optionsFor(layouts, design, [{ id: 0, value: 1 }, ...(layouts.beside ?? []).map(([id, value]) => ({ id, value }))]) });
	return handle;
}
