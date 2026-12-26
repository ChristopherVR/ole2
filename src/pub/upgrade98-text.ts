/**
 * Bring the text stream of a Publisher 98 or 2000 file into the form of the
 * current format. Stories, styles, links and fields keep their place.
 *
 * @module pub/upgrade98-text
 */

import { LINK_KIND, stored } from './edit-text.js';
import { encodeBlock, FT, joinBytes, longField, numberOf, QUILL, structField, u32, viewOf, wordField, type PubField } from './fields.js';
import type { OldPalette } from './publisher98-shapes.js';
import { translate, translateTabs } from './publisher98-text.js';
import { chunkOf, withChunk, type PubQuill, type QuillRun } from './quill.js';
import { CP, PP, readStoredStyles, writeStoredStyles } from './text-format.js';
import { isLink, readTokens, TOKEN_KIND, tokenKind, tokenText, writeTokens, type QuillToken } from './tokens.js';

const LONG = FT.long | QUILL;
/** A list as one number: a bullet character or the kind of number, and the separator in the high half. */
const OLD_LIST = 0x14;
const OLD_NUMBERS: Readonly<Record<number, number>> = { 2: 0, 3: 4, 4: 3 };
const BULLET = 23;
const NO_LIST = 255;
const FIRST_BULLET = 0x20;
/** Separators that old files were seen with: a parenthesis and a full stop. */
const PERIOD = 2;
const SEPARATORS = [0, PERIOD];
/** Kind of a link to a mail address. */
const MAIL = 4;
const COMPLEX_SIZE = 0x39;
/** Language of a date, stated once more on its text. */
const DATE_LANGUAGE = 0x3e;
const CHARACTER = new Set<number>([0, COMPLEX_SIZE, ...Object.values(CP)]);
/** Stated by styles of both formats; its meaning is not known. */
const STYLE_MARK = 0x30;
const PARAGRAPH = new Set<number>([0, STYLE_MARK, ...Object.values(PP)]);
/** Position of the language in the stored string of a date, and the calendar that follows in the current format. */
const DATE = { language: 2, pattern: 3, calendar: 0x1f } as const;

const fullColor = (index: number): PubField =>
	structField(CP.fill, [wordField(0, 1, FT.short | QUILL), longField(1, index, LONG), longField(2, 100000, LONG)], FT.struct | QUILL);

function characterFields(fields: readonly PubField[], colors: number[], palette: OldPalette, lost: Set<string>): PubField[] {
	const known = fields.filter((field) => CHARACTER.has(field.id) || field.id === 0x2e);
	if (known.length !== fields.length) lost.add('unknown text formatting');
	return translate(known, colors, palette)
		.flatMap((field) => (field.id === CP.color ? [field, fullColor(numberOf(field.fields, 0) ?? 0)] : [field]))
		.sort((a, b) => a.id - b.id);
}
function paragraphFields(fields: readonly PubField[], lost: Set<string>): PubField[] {
	const known = fields.filter((field) => field.id === OLD_LIST || PARAGRAPH.has(field.id));
	if (known.length !== fields.length) lost.add('unknown text formatting');
	return translateTabs(known)
		.flatMap((field) => (field.id === OLD_LIST ? listFields(numberOf([field], OLD_LIST) ?? 0, lost) : [field]))
		.sort((a, b) => a.id - b.id);
}
function listFields(value: number, lost: Set<string>): PubField[] {
	const [code, separator] = [value & 0xffff, value >>> 16];
	const list = (style: number, bullet: number, mark: number): PubField[] => [
		structField(PP.list, [longField(0, style, LONG), longField(1, bullet, LONG), longField(2, 0, LONG)], FT.struct | QUILL),
		longField(PP.listSeparator, mark * 0x10000, LONG),
	];
	if (code >= FIRST_BULLET) return list(BULLET, code, 0);
	const style = OLD_NUMBERS[code];
	if (style === undefined) {
		if (code) lost.add('numbering of an unknown kind');
		return list(NO_LIST, 0, 0);
	}
	if (!SEPARATORS.includes(separator)) lost.add('characters behind list numbers, now full stops');
	return list(style, 0, SEPARATORS.includes(separator) ? separator : PERIOD);
}

/** Links and fields that both formats have. */
function upgradeTokens(quill: PubQuill, story: number, lost: Set<string>): { tokens: QuillToken[]; dates: { start: number; end: number; language: number }[] } {
	const tokens: QuillToken[] = [];
	const dates: { start: number; end: number; language: number }[] = [];
	const base = quill.stories[story]!.start;
	for (const token of readTokens(quill, story)?.tokens ?? []) {
		const kind = tokenKind(token);
		const text = tokenText(token);
		if (isLink(token) && (kind === LINK_KIND.url || kind === MAIL || kind === LINK_KIND.page) && text) tokens.push(token);
		else if (!isLink(token) && kind === TOKEN_KIND.pageNumber) tokens.push(token);
		else if (!isLink(token) && kind === TOKEN_KIND.date && text && text.length > DATE.pattern) {
			const value = stored(text.slice(0, DATE.pattern) + String.fromCharCode(DATE.calendar) + text.slice(DATE.pattern));
			tokens.push({ ...token, value });
			dates.push({ start: base + token.start, end: base + token.start + token.length, language: text.charCodeAt(DATE.language) });
		} else lost.add(isLink(token) ? 'links of an unknown kind' : 'fields other than page numbers and dates, kept as text');
	}
	return { tokens, dates };
}
function markDates(runs: readonly QuillRun[], dates: readonly { start: number; end: number; language: number }[]): QuillRun[] {
	const next: QuillRun[] = [];
	let from = 0;
	let at = 0;
	for (const run of runs) {
		while (from < run.end) {
			while (dates[at] && dates[at]!.end <= from) at++;
			const date = dates[at];
			const inside = date !== undefined && date.start <= from;
			const end = Math.min(run.end, date ? (inside ? date.end : date.start) : run.end);
			next.push({ end, fields: inside ? [...run.fields, longField(DATE_LANGUAGE, date.language, LONG)].sort((a, b) => a.id - b.id) : run.fields });
			from = end;
		}
	}
	return next;
}

/** Colour that text without one has, and the one that stands for no colour. */
const FIRST_COLORS = [0x08000000, 0];
function colorList(colors: readonly number[]): Uint8Array {
	const items = colors.map((value, i) =>
		encodeBlock([
			longField(1, value, LONG),
			...(i ? [] : [longField(2, -1, LONG), longField(3, 0x20000000, LONG), longField(4, -1, LONG), longField(5, -1, LONG)]),
			{ id: 6, type: FT.blob | QUILL, data: new Uint8Array(2) },
		]),
	);
	return joinBytes([u32(colors.length), u32(16 + 12 * colors.length), u32(0), ...items]);
}

/** `current` is the text stream of an empty publication. */
export function upgradeText(old: PubQuill, current: PubQuill, palette: OldPalette, lost: Set<string>): PubQuill {
	const colors = [...FIRST_COLORS];
	const characters = old.characters.map((run) => ({ end: run.end, fields: characterFields(run.fields, colors, palette, lost) }));
	const paragraphs = old.paragraphs.map((run) => ({ end: run.end, fields: paragraphFields(run.fields, lost) }));
	const styles = readStoredStyles(old).map((style) => ({
		...style,
		character: characterFields(style.character, colors, palette, lost),
		ownCharacter: characterFields(style.ownCharacter, colors, palette, lost),
		paragraph: paragraphFields(style.paragraph, lost),
		ownParagraph: paragraphFields(style.ownParagraph, lost),
	}));
	const kept = old.chunks.filter((chunk) => ['STSH', 'FONT', 'TCD', 'TOKN'].includes(chunk.name));
	const own = current.chunks.filter((chunk) => ['SGP', 'INK'].includes(chunk.name));
	let next: PubQuill = {
		...old,
		head: current.head,
		chunks: [...kept.filter((chunk) => chunk.name === 'STSH'), ...own, ...kept.filter((chunk) => chunk.name !== 'STSH')],
		stories: old.stories.map((story, i) => ({ ...story, fields: i ? [] : [longField(0, 5, LONG)] })),
		paragraphs,
		characters,
	};
	const upgraded = next.stories.map((_, i) => upgradeTokens(old, i, lost));
	upgraded.forEach(({ tokens }, i) => {
		const table = readTokens(next, i);
		if (table) next = writeTokens(next, i, { ...table, tokens });
	});
	const dates = upgraded.flatMap((story) => story.dates).sort((a, b) => a.start - b.start);
	next = writeStoredStyles({ ...next, characters: markDates(next.characters, dates) }, styles);
	return withChunk(next, 'PL', 0, colorList(colors), 'PL');
}
/** Links to pages name them by number, which is another one in the new file. */
export function relinkPages(quill: PubQuill, pages: ReadonlyMap<number, number>, lost: Set<string>): PubQuill {
	let next = quill;
	quill.stories.forEach((_, story) => {
		const table = readTokens(quill, story);
		if (!table?.tokens.some((token) => isLink(token) && tokenKind(token) === LINK_KIND.page)) return;
		const tokens = table.tokens.flatMap((token): QuillToken[] => {
			if (!isLink(token) || tokenKind(token) !== LINK_KIND.page) return [token];
			const page = pages.get(tokenText(token)?.charCodeAt(0) ?? 0);
			if (page === undefined) lost.add('links to missing pages');
			return page === undefined ? [] : [{ ...token, value: stored(String.fromCharCode(page)) }];
		});
		next = writeTokens(next, story, { ...table, tokens });
	});
	return next;
}
/** Whether the stream has what every publication needs. */
export const hasTextTables = (quill: PubQuill): boolean =>
	[0, 1, 2].every((index) => chunkOf(quill, 'STSH', index)) && (chunkOf(quill, 'FONT')?.data.length ?? 0) > 20 && viewOf(chunkOf(quill, 'FONT')!.data).getUint32(4, true) > 0;
