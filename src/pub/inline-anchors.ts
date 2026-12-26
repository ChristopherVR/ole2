/**
 * Where shapes stand in a story (EOBJ chunks). Each one is one character of the
 * text, U+FFFC, and is filed by a number that its object has too.
 *
 * @module pub/inline-anchors
 */

import { FT, joinBytes, PubFormatError, QUILL, u32, viewOf, wordField, type PubField } from './fields.js';
import { chunkOf, readTable, withChunk, writeTable, type PubQuill } from './quill.js';
import { CP } from './text-format.js';

const NAME = 'EOBJ';
const FLAGS = 0xff00;
/** What a character that stands for a shape has in the place of an ordinary one. */
const SPECIAL = 2;
export const ANCHOR = '\ufffc';

export interface InlineAnchor {
	/** Position in the story. */
	readonly at: number;
	readonly id: number;
}

export function readAnchors(quill: PubQuill, story: number): readonly InlineAnchor[] {
	const chunk = chunkOf(quill, NAME, story);
	if (!chunk) return [];
	const { size, positions, rest } = readTable(chunk.data);
	const count = positions.length - 1;
	const { start, end } = quill.stories[story]!;
	if (size !== 4 || rest.length < count * 4) throw new PubFormatError('Unknown list of shapes in a text');
	const view = viewOf(rest);
	return positions.slice(0, count).map((at, i) => {
		if (at >= end - start || (i && at <= positions[i - 1]!)) throw new PubFormatError('Invalid position of a shape in a text');
		return { at, id: view.getUint32(i * 4, true) };
	});
}
export function writeAnchors(quill: PubQuill, story: number, anchors: readonly InlineAnchor[]): PubQuill {
	if (!anchors.length) return chunkOf(quill, NAME, story) ? withChunk(quill, NAME, story, undefined) : quill;
	const { start, end } = quill.stories[story]!;
	const list = [...anchors].sort((a, b) => a.at - b.at);
	return withChunk(quill, NAME, story, writeTable({ size: 4, flags: FLAGS, positions: [...list.map((item) => item.at), end - start], rest: joinBytes(list.map((item) => u32(item.id))) }));
}
/** The look of a run as one that stands for something else. `fields` are those of ordinary text. */
export const specialRun = ([lead, ...rest]: readonly PubField[], what: number): PubField[] => [lead!, wordField(CP.special, what, FT.short | QUILL), ...rest];
export const anchorRun = (fields: readonly PubField[]): PubField[] => specialRun(fields, SPECIAL);

/**
 * The anchors after [start, end) was replaced by `text`. Characters of new text that stand
 * for shapes take over the replaced ones in order, so that text can be written back changed.
 */
export function moveAnchors(anchors: readonly InlineAnchor[], start: number, end: number, text: string): readonly InlineAnchor[] {
	const replaced = anchors.filter(({ at }) => at >= start && at < end);
	const kept: InlineAnchor[] = [];
	for (let at = text.indexOf(ANCHOR); at >= 0 && kept.length < replaced.length; at = text.indexOf(ANCHOR, at + 1)) kept.push({ at: start + at, id: replaced[kept.length]!.id });
	const delta = text.length - (end - start);
	return [...anchors.filter(({ at }) => at < start), ...kept, ...anchors.filter(({ at }) => at >= end).map(({ at, id }) => ({ at: at + delta, id }))];
}
