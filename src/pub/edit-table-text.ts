/** Texts of added and removed table cells. */

import { withoutLayout } from './layout.js';
import type { PubField } from './fields.js';
import type { PubQuill, QuillRun } from './quill.js';
import { readCellEnds, readTokens, writeCellEnds, writeTokens, type QuillToken } from './tokens.js';

const cut = (runs: readonly QuillRun[], start: number, end: number, to: number): QuillRun[] => {
	const found: QuillRun[] = [];
	let from = 0;
	for (const run of runs) {
		const low = Math.max(from, start);
		const high = Math.min(run.end, end);
		if (high > low) found.push({ end: to + high - start, fields: run.fields });
		from = run.end;
		if (from >= end) break;
	}
	return found;
};
const lookBefore = (runs: readonly QuillRun[], position: number): readonly PubField[] => runs.find((run) => run.end > position)!.fields;

/**
 * Build the story again from its cells. A number names an old cell, undefined
 * a new empty one, which takes the look of the cell before it.
 */
export function addTableText(quill: PubQuill, story: number, cells: readonly (number | undefined)[]): PubQuill {
	const { start: base, end: limit } = quill.stories[story]!;
	const ends = readCellEnds(quill, story) ?? [limit - base - 1];
	const range = (cell: number): [number, number] => [base + (cell ? ends[cell - 1]! + 1 : 0), base + ends[cell]! + 1];
	const tokens = readTokens(quill, story);
	const moved: QuillToken[] = [];
	const nextEnds: number[] = [];
	const characters: QuillRun[] = [];
	const paragraphs: QuillRun[] = [];
	let text = '';
	let last = 0;
	for (const cell of cells) {
		const at = base + text.length;
		if (cell === undefined) {
			const mark = range(last)[1] - 1;
			text += '\r';
			characters.push({ end: at + 1, fields: lookBefore(quill.characters, mark) });
			paragraphs.push({ end: at + 1, fields: lookBefore(quill.paragraphs, mark) });
		} else {
			const [from, to] = range(cell);
			for (const token of tokens?.tokens ?? [])
				if (base + token.start >= from && base + token.start < to) moved.push({ ...token, start: base + token.start - from + at - base });
			text += quill.text.slice(from, to);
			characters.push(...cut(quill.characters, from, to, at));
			paragraphs.push(...cut(quill.paragraphs, from, to, at));
			last = cell;
		}
		nextEnds.push(text.length - 1);
	}
	const delta = text.length - (limit - base);
	const splice = (runs: readonly QuillRun[], own: readonly QuillRun[]): QuillRun[] => [
		...cut(runs, 0, base, 0),
		...own,
		...cut(runs, limit, quill.text.length, limit + delta),
	];
	let next: PubQuill = withoutLayout({
		...quill,
		text: quill.text.slice(0, base) + text + quill.text.slice(limit),
		stories: quill.stories.map((item, i) => (i < story ? item : { ...item, start: item.start + (i > story ? delta : 0), end: item.end + delta })),
		characters: splice(quill.characters, characters),
		paragraphs: splice(quill.paragraphs, paragraphs),
	});
	next = writeCellEnds(next, story, nextEnds);
	return tokens ? writeTokens(next, story, { ...tokens, tokens: moved }) : next;
}
export const removeTableText = (quill: PubQuill, story: number, kept: readonly number[]): PubQuill => addTableText(quill, story, kept);
