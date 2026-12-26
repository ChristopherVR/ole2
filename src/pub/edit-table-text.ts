/** Texts of added and removed table cells. */

import { withoutLayout } from './layout.js';
import type { PubField } from './fields.js';
import { readAnchors, writeAnchors, type InlineAnchor } from './inline-anchors.js';
import type { PubQuill, QuillRun } from './quill.js';
import { readCellEnds, readTokens, writeCellEnds, writeTokens, type QuillToken } from './tokens.js';

/** The runs of one range, moved so that it starts at `to`. */
export const cut = (runs: readonly QuillRun[], start: number, end: number, to: number): QuillRun[] => {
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
const lookAt = (runs: readonly QuillRun[], position: number): readonly PubField[] => runs.find((run) => run.end > position)!.fields;

/** Text of a cell that is written again: old cells joined with spaces, or none for an empty cell. */
export interface CellText {
	readonly from: readonly number[];
	/** Old cell that an empty cell, and the end of joined ones, look like. */
	readonly look: number;
	/** What stands between joined texts; a space when missing. */
	readonly between?: string;
}
/** Build the story of a table again from its cells. */
export function setTableText(quill: PubQuill, story: number, cells: readonly CellText[]): PubQuill {
	const { start: base, end: limit } = quill.stories[story]!;
	const ends = readCellEnds(quill, story) ?? [limit - base - 1];
	/** Characters of an old cell without its last paragraph mark. */
	const range = (cell: number): [number, number] => [base + (cell ? ends[cell - 1]! + 1 : 0), base + ends[cell]!];
	const tokens = readTokens(quill, story);
	const moved: QuillToken[] = [];
	const anchors = readAnchors(quill, story);
	const nextAnchors: InlineAnchor[] = [];
	const nextEnds: number[] = [];
	const characters: QuillRun[] = [];
	const paragraphs: QuillRun[] = [];
	const parts: string[] = [];
	let length = 0;
	const push = (value: string): void => void (parts.push(value), (length += value.length));
	for (const { from, look, between = ' ' } of cells) {
		const filled = from.length > 1 ? from.filter((cell) => range(cell)[1] > range(cell)[0]) : from;
		filled.forEach((cell, i) => {
			const [start, end] = range(cell);
			if (i && between) {
				push(between);
				characters.push({ end: base + length, fields: characters.at(-1)?.fields ?? lookAt(quill.characters, start) });
			}
			const at = base + length;
			for (const token of tokens?.tokens ?? [])
				if (base + token.start >= start && base + token.start < end) moved.push({ ...token, start: base + token.start - start + at - base });
			for (const { at: old, id } of anchors) if (base + old >= start && base + old < end) nextAnchors.push({ at: old - start + at, id });
			characters.push(...cut(quill.characters, start, end, at));
			paragraphs.push(...cut(quill.paragraphs, start, end, at).filter((run) => run.end < at + end - start || quill.text[end - 1] === '\r'));
			push(quill.text.slice(start, end));
		});
		// The mark at the end of a single paragraph looks like that of the first cell.
		const last = filled.at(-1);
		const single = filled.every((cell) => !quill.text.slice(...range(cell)).includes('\r'));
		const mark = range(last === undefined || single ? look : last)[1];
		push('\r');
		characters.push({ end: base + length, fields: lookAt(quill.characters, mark) });
		paragraphs.push({ end: base + length, fields: lookAt(quill.paragraphs, mark) });
		nextEnds.push(length - 1);
	}
	const text = parts.join('');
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
	next = writeAnchors(writeCellEnds(next, story, nextEnds), story, nextAnchors);
	return tokens ? writeTokens(next, story, { ...tokens, tokens: moved }) : next;
}
