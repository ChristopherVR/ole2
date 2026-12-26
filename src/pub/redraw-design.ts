/**
 * Drawing a Design Gallery object again for another design. Shapes that the new
 * design also has keep their text or picture and take its place and look; the
 * others go, and what is missing is drawn. Shapes without a part of the design
 * are the user's own and stay.
 *
 * @module pub/redraw-design
 */

import { DESIGNS, type DesignLayouts, type DesignRow } from './design-layouts.js';
import { readDesignObject, setDesignObject, setDesignPart } from './design-objects.js';
import type { PptColor } from '../ppt/edit/text-format.js';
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
const inkOf = (color: number | string): PptColor => (typeof color === 'number' ? { scheme: color } : { rgb: color });

function draw(page: PubPage, row: Row, frame: PubRect, scale: number): PubShape {
	if (row.form === 'line') return page.addLine({ x: frame.x, y: frame.y }, { x: frame.x + frame.width, y: frame.y + frame.height });
	if (row.form !== 'text') return page.addShape(row.form, frame);
	const shape = page.addTextBox(frame, row.look.text!.sample);
	dress(shape, row, scale);
	return shape;
}
function dress(shape: PubShape, { form, look }: Row, scale: number): void {
	if (form !== 'line') shape.setFill(look.fill === undefined ? { visible: false } : { visible: true, type: 'solid', color: inkOf(look.fill) });
	if (!shape.borderArt) shape.setLine(look.line ? { visible: true, widthPoints: look.line[0], color: inkOf(look.line[1]) } : { visible: false });
	if (look.adjust) shape.setAdjustments(look.adjust);
	if (look.flip !== undefined) shape.flipVertical = look.flip;
	if (!look.text || !shape.text) return;
	const { font, align = 'left', margins, fit = 'bestFit' } = look.text;
	const [left, top, right, bottom] = margins;
	shape.setMargins({ left, top, right, bottom });
	shape.textFit = fit;
	const size = Math.max(1, Math.round((font.fontSizePoints ?? 10) * scale * 10) / 10);
	shape.text.format({ bold: false, italic: false, allCaps: false, smallCaps: false, color: { scheme: 0 }, trackingPercent: 100, kerningPoints: 0, ...font, fontSizePoints: size });
	shape.text.formatParagraphs({ alignment: align });
}

const groundOf = ({ white }: DesignLayouts, design: number): PubFillChange => (white?.includes(design) ? { visible: true, type: 'solid', color: { rgb: 'FFFFFF' } } : { visible: false });
function layoutsOf(wizardId: number, design: number): DesignLayouts {
	const layouts = DESIGNS.get(wizardId) ?? refusePub(`The designs of wizard ${wizardId} are not known`);
	if (!Number.isInteger(design) || design < 1 || design > layouts.designs.length) refusePub(`This object has designs 1 to ${layouts.designs.length}`);
	return layouts;
}
const optionsFor = ({ option, values }: DesignLayouts, design: number, old: readonly { readonly id: number; readonly value: number }[]): { id: number; value: number }[] => {
	const value = values[design - 1];
	return [...old.filter((item) => item.id !== option), ...(value === undefined ? [] : [{ id: option, value }])];
};
/** Number of the design that the options name; undefined for a wizard that is not known. */
export function designOf(session: PubSession, handle: number): number | undefined {
	const object = readDesignObject(session, handle);
	const layouts = object && DESIGNS.get(object.wizardId);
	const value = layouts && object.options.find((item) => item.id === layouts.option)?.value;
	const index = layouts ? layouts.values.indexOf(value) : -1;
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
	const before = new Set((now === undefined ? [] : layouts.designs[now - 1]!).map(rowOf).map(({ tag }) => tag));
	const size = layouts.sizes[design - 1]!;
	const scale = Math.min(ground.width / size[0], ground.height / size[1]);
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
			dress(found, row, scale);
			if (measure && row.look.text && found.text?.text) found.fitText(measure);
		} else {
			found = draw(page, row, place, scale);
			if (row.form !== 'text') dress(found, row, scale);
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
	const scale = Math.min(frame.width / size[0], frame.height / size[1]);
	const ground = page.addShape('rectangle', frame);
	ground.setFill(groundOf(layouts, design));
	ground.setLine({ visible: false });
	setDesignPart(session, ground.id, { tag: GROUND });
	const shapes = layouts.designs[design - 1]!.map(rowOf).map((row) => {
		const shape = draw(page, row.form === 'picture' ? { ...row, form: 'rectangle' } : row, placed(row, size, frame), scale);
		if (row.form !== 'text') dress(shape, row, scale);
		if (row.look.turn) shape.rotationDegrees = row.look.turn;
		setDesignPart(session, shape.id, { tag: row.tag, instance: row.instance });
		return shape;
	});
	const handle = group(session, [ground, ...shapes].map((shape) => shape.id));
	setDesignObject(session, handle, { wizardId, options: optionsFor(layouts, design, [{ id: 0, value: 1 }]) });
	return handle;
}
