/**
 * Changes to the text of a story. Every table that holds positions - runs,
 * paragraphs, table cells, links and fields - moves with the text.
 *
 * @module pub/edit-text
 */

import { FT, longField, QUILL, u16, viewOf, joinBytes, type PubField } from './fields.js';
import type { PubQuill, QuillRun } from './quill.js';
import { cut } from './edit-table-text.js';
import { refusePub } from './refusal.js';
import {
	applyChanges,
	characterChanges,
	CP,
	paragraphChanges,
	TextTableEditor,
	type PubCharacterChange,
	type PubParagraphChange,
} from './text-format.js';
import { withoutLayout } from './layout.js';
import { anchorRun, moveAnchors, readAnchors, specialRun, writeAnchors } from './inline-anchors.js';
import { isLink, linkFields, readCellEnds, readTokens, TOKEN_KIND, tokenKind, writeCellEnds, writeTokens, type QuillToken, type TokenTable } from './tokens.js';

export interface TextRange {
	readonly start: number;
	readonly end: number;
}
const MAX_TEXT = 10_000_000;

/** Line ends become paragraph marks; other control characters have a meaning here. */
export function editableText(value: unknown): string {
	if (typeof value !== 'string') refusePub('Text must be a string');
	const text = value.replace(/\r\n?|\n/gu, '\r');
	if (/[^\P{Cc}\t\r\v]/u.test(text)) refusePub('Text contains control characters');
	if (/\p{Cs}/u.test(text)) refusePub('Text contains half of a surrogate pair');
	if (text.length > MAX_TEXT) refusePub('Text is too long');
	return text;
}
export function checkRange(range: TextRange, length: number): TextRange {
	const { start, end } = range;
	if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end < start || end > length)
		refusePub('Text range is outside the text');
	return range;
}

const runAt = (runs: readonly QuillRun[], position: number): QuillRun => runs.find((run) => run.end > position) ?? runs.at(-1)!;
/** The mark of a placeholder has the same number as the empty field every run starts with. */
const isPlaceholder = (field: PubField): boolean => field.id === CP.special && (field.type & ~QUILL) === FT.short;
/** Without the properties that belong to the placeholder of a field, not to its look. */
export const plainRun = (fields: readonly PubField[]): readonly PubField[] =>
	fields.some(isPlaceholder) ? fields.filter((field) => !isPlaceholder(field) && field.id !== CP.fieldMark) : fields;
/** The look of a run as the placeholder of a field. */
export const placeholderRun = (fields: readonly PubField[], mark: number): PubField[] => {
	return specialRun(applyChanges(plainRun(fields), new Map([[CP.fieldMark, longField(CP.fieldMark, mark, FT.long | QUILL)]])), SPECIAL);
};
const SPECIAL = 5;

/** Replace part of a run list and shift what follows. */
function spliceRuns(runs: readonly QuillRun[], start: number, end: number, inserted: readonly QuillRun[], delta: number): QuillRun[] {
	const next: QuillRun[] = [];
	const push = (run: QuillRun): void => {
		if (run.end > (next.at(-1)?.end ?? 0)) next.push(run);
	};
	for (const run of runs) if (run.end <= start) push(run);
	const first = runs.find((run) => run.end > start);
	if (first && start > 0) push({ end: start, fields: first.fields });
	for (const run of inserted) push(run);
	for (const run of runs) if (run.end > end) push({ end: run.end + delta, fields: run.fields });
	return next;
}

function moveToken(token: QuillToken, start: number, end: number, delta: number): QuillToken[] {
	const last = token.start + token.length;
	if (token.start >= end) return [{ ...token, start: token.start + delta }];
	if (last <= start) return [token];
	const kept = Math.max(0, start - token.start) + Math.max(0, last - end);
	if (!kept) return [];
	// Text typed inside a link belongs to it; text that crosses its edge does not.
	const inside = token.start < start && last > end;
	const added = inside ? delta + (end - start) : 0;
	const from = token.start < start ? token.start : end + delta;
	return [{ ...token, start: from, length: kept + added }];
}

/** Fields that have marks around their parts. */
const FRAMED: ReadonlySet<number> = new Set([TOKEN_KIND.phonetic, TOKEN_KIND.horizontalInVertical]);
/** A change replaces such a field as a whole or stays within one of its parts. */
function checkFramed(text: string, at: number, start: number, end: number): void {
	if (end <= at || start >= at + text.length || (start <= at && end >= at + text.length)) return;
	if (start === at || /[\ufeff\ufffe\uffff]/u.test(text.slice(Math.max(0, start - at), end - at))) refusePub('The change covers a part of a text with a phonetic guide or of horizontal text in vertical text');
}

/** Replace [start, end) of a story. The final paragraph mark stays. */
export function replaceStoryText(quill: PubQuill, story: number, range: TextRange, value: string): PubQuill {
	const text = editableText(value);
	const { start: base, end: limit } = quill.stories[story]!;
	const { start, end } = checkRange(range, limit - base - 1);
	const cells = readCellEnds(quill, story);
	if (cells) {
		const owner = cells.findIndex((cell) => cell >= start);
		if (cells[owner]! < end) refusePub('A change must stay within one table cell');
	}
	const framed = (readTokens(quill, story)?.tokens ?? []).filter((token) => !isLink(token) && FRAMED.has(tokenKind(token)));
	for (const token of framed) checkFramed(quill.text.slice(base + token.start, base + token.start + token.length), token.start, start, end);
	const delta = text.length - (end - start);
	const from = base + start;
	const to = base + end;
	// New text looks like the text it replaces, or like what stands before it.
	const before = quill.text[from - 1];
	const look = plainRun(runAt(quill.characters, end > start || !start || before === '\r' ? from : from - 1).fields);
	const nextText = quill.text.slice(0, from) + text + quill.text.slice(to);
	const anchors = readAnchors(quill, story);
	const moved = moveAnchors(anchors, start, end, text);
	const added: QuillRun[] = [];
	for (const { at } of moved.filter((item) => item.at >= start && item.at < start + text.length)) {
		if (at > start) added.push({ end: base + at, fields: look });
		added.push({ end: base + at + 1, fields: anchorRun(look) });
	}
	if (text) added.push({ end: from + text.length, fields: look });
	const next: PubQuill = {
		...quill,
		text: nextText,
		stories: quill.stories.map((item, i) =>
			i < story ? item : { ...item, start: item.start + (i > story ? delta : 0), end: item.end + delta },
		),
		characters: spliceRuns(quill.characters, from, to, added, delta),
		paragraphs: spliceParagraphs(quill, { base, limit, from, to }, text, nextText),
	};
	let result = withoutLayout(next);
	if (anchors.length) result = writeAnchors(result, story, moved);
	const tokens = readTokens(quill, story);
	if (tokens) result = writeTokens(result, story, { ...tokens, tokens: tokens.tokens.flatMap((token) => moveToken(token, start, end, delta)) });
	if (cells) result = writeCellEnds(result, story, cells.map((cell) => (cell >= end ? cell + delta : cell)));
	return result;
}
/** Paragraph formatting belongs to paragraph marks: one run for each in the changed story. */
function spliceParagraphs(
	quill: PubQuill,
	{ base, limit, from, to }: { base: number; limit: number; from: number; to: number },
	text: string,
	nextText: string,
): QuillRun[] {
	const delta = text.length - (to - from);
	const look = (position: number): readonly PubField[] => runAt(quill.paragraphs, position).fields;
	const changed = text.includes('\r') || quill.text.slice(from, to).includes('\r');
	const own: QuillRun[] = [];
	let joined = false;
	for (let at = nextText.indexOf('\r', base); at >= 0 && at < limit + delta; at = nextText.indexOf('\r', at + 1)) {
		const behind = at >= from + text.length;
		const first = behind && !joined;
		if (behind) joined = true;
		const source = at < from ? at : !behind || (first && changed) ? from : at - delta;
		own.push({ end: at + 1, fields: look(source) });
	}
	return spliceRuns(quill.paragraphs, base, limit, own, delta);
}

export function formatRuns(runs: readonly QuillRun[], start: number, end: number, format: (fields: readonly PubField[]) => PubField[]): QuillRun[] {
	const next: QuillRun[] = [];
	let from = 0;
	for (const run of runs) {
		const cuts = [Math.min(run.end, Math.max(from, start)), Math.min(run.end, Math.max(from, end)), run.end];
		let at = from;
		cuts.forEach((cut, i) => {
			if (cut <= at) return;
			next.push({ end: cut, fields: i === 1 ? format(run.fields) : run.fields });
			at = cut;
		});
		from = run.end;
	}
	return next;
}

export function formatStoryCharacters(
	quill: PubQuill,
	story: number,
	range: TextRange,
	change: PubCharacterChange,
	scheme: readonly (string | undefined)[],
): PubQuill {
	const { start: base, end: limit } = quill.stories[story]!;
	const { start, end } = checkRange(range, limit - base);
	const editor = new TextTableEditor(quill, scheme);
	const changes = characterChanges(change, editor);
	if (!changes.size || start === end) return quill;
	return withoutLayout({
		...editor.quill,
		characters: formatRuns(quill.characters, base + start, base + end, (fields) => applyChanges(fields, changes)),
	});
}
export function formatStoryParagraphs(
	quill: PubQuill,
	story: number,
	range: TextRange,
	change: PubParagraphChange,
	scheme: readonly (string | undefined)[],
): PubQuill {
	const { start: base, end: limit } = quill.stories[story]!;
	const { start, end } = checkRange(range, limit - base);
	const editor = new TextTableEditor(quill, scheme);
	const changes = paragraphChanges(change, editor);
	if (!changes.size) return quill;
	const from = base + start ? quill.text.lastIndexOf('\r', base + start - 1) + 1 : 0;
	const last = Math.max(base + start, base + end - 1);
	const to = Math.min(limit, quill.text.indexOf('\r', last) + 1);
	return withoutLayout({
		...editor.quill,
		paragraphs: formatRuns(quill.paragraphs, Math.max(base, from), to, (fields) => applyChanges(fields, changes)),
	});
}

/** A page by its place among the others. */
export type PubPagePosition = 'first' | 'last' | 'next' | 'previous';
export type PubLinkTarget = { readonly url: string } | { readonly pageId: number } | { readonly page: PubPagePosition };
export const LINK_KIND = { url: 1, position: 2, page: 3, mail: 4 } as const;
export const PAGE_POSITION: Readonly<Record<PubPagePosition, number>> = { previous: 1, next: 2, first: 3, last: 4 };
/** A string as the string lists hold it. */
export const stored = (text: string): Uint8Array => {
	const data = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) viewOf(data).setUint16(i * 2, text.charCodeAt(i), true);
	return joinBytes([u16(text.length), data]);
};
const LINK_COLOR = 5;

/**
 * Turn text into a hyperlink with the look Publisher gives one. As in Publisher, it
 * takes the place of the links it covers, and links never overlap in part.
 */
export function addStoryLink(
	from: PubQuill,
	story: number,
	range: TextRange,
	target: PubLinkTarget,
	scheme: readonly (string | undefined)[],
): PubQuill {
	const { start: base, end: limit } = from.stories[story]!;
	const { start, end } = checkRange(range, limit - base - 1);
	const covered = (readTokens(from, story)?.tokens ?? []).filter((token) => isLink(token) && token.start >= start && token.start + token.length <= end);
	const quill = covered.reduce((next, token) => removeStoryLink(next, story, token.start), from);
	if (start === end || !/[^\r]/u.test(quill.text.slice(base + start, base + end))) refusePub('A link needs text');
	const read: TokenTable = readTokens(quill, story) ?? { tokens: [], flags: 0x1ffff };
	// A field inside a link becomes plain text, as in Publisher.
	const table: TokenTable = { ...read, tokens: read.tokens.filter((token) => token.start < start || token.start + token.length > end) };
	if (table.tokens.some((token) => token.start < end && token.start + token.length > start)) refusePub('The text already has a link or field');
	let value: Uint8Array;
	let kind: number;
	if ('url' in target) {
		if (typeof target.url !== 'string' || !target.url || target.url.length > 2048 || /[\0-\x20]/u.test(target.url)) refusePub('Invalid link address');
		value = stored(target.url);
		kind = /^mailto:/iu.test(target.url) ? LINK_KIND.mail : LINK_KIND.url;
	} else if ('page' in target) {
		if (!Object.hasOwn(PAGE_POSITION, target.page)) refusePub('A link leads to the first, last, next or previous page');
		value = stored(String.fromCharCode(PAGE_POSITION[target.page]));
		kind = LINK_KIND.position;
	} else {
		value = stored(String.fromCharCode(target.pageId));
		kind = LINK_KIND.page;
	}
	const token: QuillToken = { start, length: end - start, fields: linkFields(kind, end - start), extra: [], value };
	const tokens = [...table.tokens, token].sort((a, b) => a.start - b.start);
	const editor = new TextTableEditor(quill, scheme);
	const changes = characterChanges({ underline: 'single', color: { scheme: LINK_COLOR } }, editor);
	changes.set(CP.underlineColor, { id: CP.underlineColor, type: FT.struct | QUILL, fields: changes.get(CP.color)!.fields! });
	const looked = formatRuns(quill.characters, base + start, base + end, (fields) => applyChanges(fields, changes));
	return writeTokens(withoutLayout({ ...editor.quill, characters: looked }), story, { ...table, tokens });
}
/** Make a link plain text again. */
export function removeStoryLink(quill: PubQuill, story: number, start: number): PubQuill {
	const table = readTokens(quill, story);
	const token = table?.tokens.find((item) => item.start === start);
	if (!table || !token) refusePub('The link no longer exists');
	const base = quill.stories[story]!.start;
	const plain = new Map<number, undefined>([CP.underline, CP.color, CP.fill, CP.underlineColor].map((id) => [id, undefined]));
	const characters = formatRuns(quill.characters, base + start, base + start + token.length, (fields) => applyChanges(fields, plain));
	return writeTokens(withoutLayout({ ...quill, characters }), story, { ...table, tokens: table.tokens.filter((item) => item !== token) });
}

/** Append a story that holds one text with one format. */
export function addStory(quill: PubQuill, texts: readonly string[], languageId = 1033): { quill: PubQuill; id: number } {
	const id = Math.max(quill.lastStoryId, ...quill.stories.map((story) => story.id), 1) + 1;
	const story = quill.stories.length;
	const base = quill.text.length;
	const text = `${texts.map(editableText).join('\r')}\r`;
	const lead = applyChanges([], new Map());
	const look = applyChanges([], new Map([[CP.language, longField(CP.language, languageId, FT.long | QUILL)]]));
	const paragraphs: QuillRun[] = [];
	for (let at = text.indexOf('\r'); at >= 0; at = text.indexOf('\r', at + 1)) paragraphs.push({ end: base + at + 1, fields: lead });
	const first = quill.stories.length ? [] : [longField(0, 5, FT.long | QUILL)];
	let next: PubQuill = withoutLayout({
		...quill,
		text: quill.text + text,
		lastStoryId: id,
		stories: [...quill.stories, { id, start: base, end: base + text.length, fields: first }],
		paragraphs: [...quill.paragraphs, ...paragraphs],
		characters: [...quill.characters, { end: base + text.length, fields: look }],
	});
	if (texts.length > 1) {
		let at = -1;
		next = writeCellEnds(next, story, texts.map((cell) => (at += editableText(cell).length + 1)));
	}
	return { quill: next, id };
}
/** Append a copy of a story with its formatting, links, fields and table cells. */
export function copyStory(quill: PubQuill, index: number): { quill: PubQuill; id: number } {
	const id = Math.max(quill.lastStoryId, ...quill.stories.map((story) => story.id), 1) + 1;
	const { start, end } = quill.stories[index]!;
	const base = quill.text.length;
	if (base + end - start > MAX_TEXT) refusePub('Text is too long');
	const story = quill.stories.length;
	let next: PubQuill = withoutLayout({
		...quill,
		text: quill.text + quill.text.slice(start, end),
		lastStoryId: id,
		stories: [...quill.stories, { id, start: base, end: base + end - start, fields: [] }],
		paragraphs: [...quill.paragraphs, ...cut(quill.paragraphs, start, end, base)],
		characters: [...quill.characters, ...cut(quill.characters, start, end, base)],
	});
	const cells = readCellEnds(quill, index);
	if (cells) next = writeCellEnds(next, story, cells);
	const tokens = readTokens(quill, index);
	return { quill: tokens ? writeTokens(next, story, tokens) : next, id };
}
export function deleteStory(quill: PubQuill, index: number): PubQuill {
	const story = quill.stories[index]!;
	const size = story.end - story.start;
	const without = (runs: readonly QuillRun[]): QuillRun[] => spliceRuns(runs, story.start, story.end, [], -size);
	const stories = quill.stories.flatMap((item, i) => {
		if (i === index) return [];
		// The first record states the values that the others inherit.
		const fields = i === 1 && index === 0 && !item.fields.length ? story.fields : item.fields;
		return [i < index ? item : { ...item, fields, start: item.start - size, end: item.end - size }];
	});
	const filed = new Set(['TCD', 'TOKN', 'EOBJ']);
	const chunks = quill.chunks.flatMap((chunk) => {
		if (!filed.has(chunk.name) || chunk.index < index) return [chunk];
		return chunk.index === index ? [] : [{ ...chunk, index: chunk.index - 1 }];
	});
	return withoutLayout({
		...quill,
		chunks,
		stories,
		text: quill.text.slice(0, story.start) + quill.text.slice(story.end),
		paragraphs: without(quill.paragraphs),
		characters: without(quill.characters),
	});
}
