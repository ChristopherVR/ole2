/**
 * What stands in a text beside its letters: shapes, letters with a phonetic guide,
 * and letters that stay side by side in vertical text. The room that each one
 * takes was measured in Publisher 16.
 *
 * @module pub/text-inserts
 */
import { readLine } from '../ppt/edit/shape-format.js';
import type { PubTextField } from './text-model.js';
import { frameOf, pageTurn } from './geometry.js';
import { readAnchors } from './inline-anchors.js';
import { inlineEntries, readInlinePlace } from './inline-shapes.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { readWrapDistances, type PubWrapDistances } from './shape-effects.js';

interface Place {
	readonly start: number;
	readonly end: number;
}
/** A shape with its line and the room around it, in points, as it is seen. */
export interface ShapeInsert extends Place {
	readonly kind: 'shape';
	readonly width: number;
	readonly height: number;
	/** Undefined for a shape that stands between the letters. */
	readonly side?: 'left' | 'right';
	/** Room between a shape at a side and the text beside it. */
	readonly gap: Readonly<Record<'left' | 'top' | 'right' | 'bottom', number>>;
}
export interface GuideInsert extends Place {
	readonly kind: 'guide';
	readonly guide: Place;
	readonly base: Place;
	readonly raise: number;
}
/** Letters side by side in vertical text. */
export interface AcrossInsert extends Place {
	readonly kind: 'across';
	readonly inner: Place;
}
export type TextInsert = ShapeInsert | GuideInsert | AcrossInsert;

const EMU = 12700;
/** Publisher places shapes in a text on a grid of 600 dots per inch. */
const DOT = 0.12;
const onGrid = (value: number): number => Math.round(value / DOT + 1e-6) * DOT;
/** Distances that Publisher takes when the shape states none; one at a side keeps only the text beside it away. */
const AUTOMATIC = 2.88;
const everywhere = (value: number): PubWrapDistances => ({ left: value, top: value, right: value, bottom: value });

/** Shapes in a part of a story, with positions from the start of this part. */
export function shapeInserts(session: PubSession, story: number, part: Place): ShapeInsert[] {
	const anchors = readAnchors(session.quill, session.storyIndex(story)).filter(({ at }) => at >= part.start && at < part.end);
	if (!anchors.length) return [];
	const entries = inlineEntries(session);
	return anchors.map(({ at, id }) => {
		const handle = entries.find((entry) => entry.id === id)?.shape ?? refusePub('A shape in the text is missing');
		const found = session.shape(handle);
		const frame = frameOf(session, found) ?? refusePub('A shape in the text has no size');
		const drawn = readLine([found.shape], []);
		const line = drawn?.visible ? (drawn.widthPoints ?? 0) : 0;
		const angle = (pageTurn(session, found).angle * Math.PI) / 180;
		const [along, across] = [Math.abs(Math.cos(angle)), Math.abs(Math.sin(angle))];
		const [width, height] = [frame.width / EMU + line, frame.height / EMU + line];
		const alignment = readInlinePlace(session, handle)?.alignment ?? 'inline';
		const own = readWrapDistances(session, found);
		const side = alignment === 'inline' ? undefined : alignment;
		const gap = own === 'automatic' ? { ...everywhere(AUTOMATIC), ...(side ? { top: 0, bottom: 0 } : {}) } : own;
		return { kind: 'shape', start: at - part.start, end: at - part.start + 1, width: onGrid(width * along + height * across), height: onGrid(width * across + height * along), gap, ...(side ? { side } : {}) };
	});
}
/** Phonetic guides and letters that stay side by side. Their text lies between marks. */
export function fieldInserts(fields: readonly PubTextField[]): TextInsert[] {
	return fields.flatMap(({ kind, start, end, guide }): TextInsert[] => {
		if (kind === 'horizontalInVertical') return [{ kind: 'across', start, end, inner: { start: start + 1, end: end - 1 } }];
		if (kind !== 'phonetic') return [];
		if (!guide) return refusePub('A phonetic guide in the text is damaged');
		const middle = start + 1 + guide.text.length;
		return [{ kind: 'guide', start, end, guide: { start: start + 1, end: middle }, base: { start: middle + 1, end: end - 1 }, raise: guide.raisePoints }];
	});
}
