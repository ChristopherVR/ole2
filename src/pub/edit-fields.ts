/**
 * Page numbers and dates that Publisher keeps up to date. A page number is one
 * placeholder character; a date is ordinary text that is written again.
 *
 * @module pub/edit-fields
 */

import { checkRange, formatRuns, formatStoryCharacters, placeholderRun, plainRun, replaceStoryText, stored, type TextRange } from './edit-text.js';
import { specialRun } from './inline-anchors.js';
import { withoutLayout } from './layout.js';
import { characterFormat, CP, type TextTables } from './text-format.js';
import { signedOf, type PubField } from './fields.js';
import type { PubQuill } from './quill.js';
import { refusePub } from './refusal.js';
import { fieldToken, isLink, readTokens, TOKEN_KIND, tokenKind, tokenText, writeTokens, type QuillToken, type TokenTable } from './tokens.js';

/** The page a page number stands for; the others are those of the next or previous linked frame. */
export type PubPageNumberOf = 'current' | 'next' | 'previous';
export const PAGE_MARK: Readonly<Record<PubPageNumberOf, number>> = { current: -1, previous: -6, next: -7 };
const PLACEHOLDER = '#';

/** Patterns Publisher offers, with the two numbers it files each one under. */
const PATTERNS = {
	'yyyy-MM-dd': [1, 5], 'dddd, MMMM d, yyyy': [1, 2], 'MMMM d, yyyy': [1, 3], 'yy-MM-dd': [1, 4], 'yy-MMM-d': [1, 6],
	'yyyy/MM/dd': [1, 7], 'MMM. d, yy': [1, 8], 'd MMMM yyyy': [1, 9], 'MMMM yy': [1, 10], 'MMM-yy': [1, 11],
	'yyyy-MM-dd h:mm am/pm': [11, 12], 'yyyy-MM-dd h:mm:ss am/pm': [11, 13], 'h:mm am/pm': [12, 14],
	'h:mm:ss am/pm': [12, 15], 'HH:mm': [12, 16], 'HH:mm:ss': [12, 17],
} as const;
export type PubDatePattern = keyof typeof PATTERNS;
const ENGLISH = 1033;

/** Where the guide stands above its text; the names with numbers spread its letters. */
export const GUIDE_ALIGNMENTS = ['default', 'zeroOneZero', 'oneTwoOne', 'center', 'left', 'right'] as const;
export interface PubPhoneticGuide {
	/** The small text. */
	readonly text: string;
	/** The text it explains. */
	readonly base: string;
	readonly alignment: (typeof GUIDE_ALIGNMENTS)[number];
	/** Distance above the text, in points. */
	readonly raisePoints: number;
	readonly fontName?: string;
	readonly fontSizePoints?: number;
}

export type PubNewField =
	/** Small text above another, for how to read it. */
	| { readonly kind: 'phonetic'; readonly guide: Partial<PubPhoneticGuide> & Pick<PubPhoneticGuide, 'text' | 'base'> }
	/** Letters that stay side by side in vertical text. */
	| { readonly kind: 'horizontalInVertical'; readonly text: string }
	| { readonly kind: 'pageNumber'; readonly page?: PubPageNumberOf }
	/** A column of the merge list, by its name. */
	| { readonly kind: 'merge'; readonly name: string }
	/** Publisher writes the current date when it opens the file; until then the text shows `date`. */
	| { readonly kind: 'date'; readonly format?: PubDatePattern; readonly date?: Date };

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
function dateText(pattern: string, date: Date): string {
	const two = (value: number): string => String(value).padStart(2, '0');
	const values: Readonly<Record<string, string>> = {
		yyyy: String(date.getFullYear()).padStart(4, '0'), yy: two(date.getFullYear() % 100), MMMM: MONTHS[date.getMonth()]!,
		MMM: MONTHS[date.getMonth()]!.slice(0, 3), MM: two(date.getMonth() + 1), dddd: DAYS[date.getDay()]!, dd: two(date.getDate()),
		d: String(date.getDate()), HH: two(date.getHours()), h: String(date.getHours() % 12 || 12), mm: two(date.getMinutes()),
		ss: two(date.getSeconds()), 'am/pm': date.getHours() < 12 ? 'AM' : 'PM',
	};
	return pattern.replace(/am\/pm|y+|M+|d+|H+|h+|m+|s+/gu, (part) => values[part] ?? part);
}

/** The pattern behind the numbers a date is filed under. */
export const datePattern = (value: string): string => value.slice(4);

/** Marks around the parts of a field, and what the first one is. */
const MARK = { open: '\ufeff', between: '\ufffe', close: '\uffff' } as const;
const SPECIAL = { phonetic: 7, horizontal: 8 } as const;
const DIGIT = 0x30;
function part(value: unknown): string {
	if (typeof value !== 'string' || !value || value.length > 255 || /[\p{Cc}\ufeff\ufffc\ufffe\uffff]/u.test(value)) refusePub('Such a field needs a text of one line with at most 255 characters');
	return value;
}
/** The parts of a text with a phonetic guide. `at` is its position in the whole text. */
export function readGuide(quill: PubQuill, token: QuillToken, at: number, tables: TextTables): PubPhoneticGuide | undefined {
	const found = /^\ufeff([^\ufffe]*)\ufffe([^\uffff]*)\uffff$/u.exec(quill.text.slice(at, at + token.length));
	if (!found) return undefined;
	const value = tokenText(token) ?? '';
	const { fontName, fontSizePoints } = characterFormat(quill.characters.find((run) => run.end > at + 1)?.fields ?? [], tables);
	return Object.freeze({
		text: found[1]!,
		base: found[2]!,
		alignment: GUIDE_ALIGNMENTS[value.charCodeAt(0) - DIGIT] ?? 'default',
		raisePoints: Math.max(0, (value.charCodeAt(1) || DIGIT) - DIGIT) / 10,
		...(fontName === undefined ? {} : { fontName }),
		...(fontSizePoints === undefined ? {} : { fontSizePoints: fontSizePoints / 2 }),
	});
}

/** Put a field at a position of a story. It looks like the text around it. */
export function insertStoryField(quill: PubQuill, story: number, at: number, field: Exclude<PubNewField, { kind: 'merge' }>, scheme: readonly (string | undefined)[] = []): PubQuill {
	const { start, end } = quill.stories[story]!;
	checkRange({ start: at, end: at }, end - start - 1);
	const known = (table: TokenTable | undefined): readonly QuillToken[] => table?.tokens ?? [];
	if (known(readTokens(quill, story)).some((token) => token.start < at && token.start + token.length > at))
		refusePub('The position is inside a link or field');
	let text = PLACEHOLDER;
	let kind: number = TOKEN_KIND.pageNumber;
	let value: Uint8Array | undefined;
	let mark: number | undefined;
	if (field?.kind === 'pageNumber') {
		const page = field.page ?? 'current';
		if (!Object.hasOwn(PAGE_MARK, page)) refusePub('Unknown page number');
		mark = PAGE_MARK[page];
	} else if (field?.kind === 'date') {
		const pattern = field.format ?? 'yyyy-MM-dd';
		const date = field.date ?? new Date();
		if (!Object.hasOwn(PATTERNS, pattern)) refusePub('Publisher has no such date format');
		if (!(date instanceof Date) || Number.isNaN(date.getTime()) || date.getFullYear() < 1 || date.getFullYear() > 9999) refusePub('Invalid date');
		text = dateText(pattern, date);
		kind = TOKEN_KIND.date;
		value = stored(String.fromCharCode(...PATTERNS[pattern], ENGLISH, 0x20) + pattern);
	} else if (field?.kind === 'phonetic') {
		const { text: guide, base, alignment = 'default', raisePoints = 10 } = field.guide ?? {};
		const place = GUIDE_ALIGNMENTS.indexOf(alignment);
		if (place < 0) refusePub(`A phonetic guide has the alignment ${GUIDE_ALIGNMENTS.join(', ')}`);
		if (!Number.isFinite(raisePoints) || raisePoints < 0 || raisePoints > 1584) refusePub('A phonetic guide is 0 to 1584 points above its text');
		text = `${MARK.open}${part(guide)}${MARK.between}${part(base)}${MARK.close}`;
		kind = TOKEN_KIND.phonetic;
		// Numbers are stored from the digit 0 on.
		value = stored(String.fromCharCode(DIGIT + place, DIGIT + Math.round(raisePoints * 10), 2));
	} else if (field?.kind === 'horizontalInVertical') {
		text = `${MARK.open}${part(field.text)}${MARK.close}`;
		kind = TOKEN_KIND.horizontalInVertical;
	} else refusePub('Unknown kind of field');
	const range: TextRange = { start: at, end: at + text.length };
	let next = replaceStoryText(quill, story, { start: at, end: at }, text);
	if (mark !== undefined) {
		const page = mark;
		next = { ...next, characters: formatRuns(next.characters, start + range.start, start + range.end, (fields) => placeholderRun(fields, page)) };
	}
	if (text.startsWith(MARK.open)) {
		const what = kind === TOKEN_KIND.phonetic ? SPECIAL.phonetic : SPECIAL.horizontal;
		next = { ...next, characters: formatRuns(next.characters, start + at, start + at + 1, (fields) => specialRun(fields, what)) };
	}
	if (field.kind === 'phonetic') {
		const { fontName, fontSizePoints, text: guide } = field.guide;
		// Publisher stores the double of the size that it shows.
		const look = { ...(fontName === undefined ? {} : { fontName }), ...(fontSizePoints === undefined ? {} : { fontSizePoints: fontSizePoints * 2 }) };
		next = formatStoryCharacters(next, story, { start: at + 1, end: at + guide.length + 2 }, look, scheme);
	}
	const table = readTokens(next, story);
	const token: QuillToken = { start: at, length: text.length, fields: fieldToken(kind, text.length), extra: [], ...(value ? { value } : {}) };
	const tokens = [...known(table), token].sort((a, b) => a.start - b.start || a.length - b.length);
	return writeTokens(withoutLayout(next), story, { flags: table?.flags ?? 0x1ffff, strings: table?.strings, tokens });
}

const fieldAt = (quill: PubQuill, story: number, at: number): QuillToken =>
	readTokens(quill, story)?.tokens.find((token) => token.start === at && !isLink(token)) ?? refusePub('The field no longer exists');
/** Take a field away with its text, or turn it into plain text. */
export function removeStoryField(quill: PubQuill, story: number, at: number, keepText: boolean): PubQuill {
	const token = fieldAt(quill, story, at);
	if (!keepText) return replaceStoryText(quill, story, { start: at, end: at + token.length }, '');
	const table = readTokens(quill, story)!;
	const base = quill.stories[story]!.start + at;
	if (tokenKind(token) === TOKEN_KIND.phonetic || tokenKind(token) === TOKEN_KIND.horizontalInVertical) {
		// The marks go, and with them the guide.
		const text = quill.text.slice(base, base + token.length);
		const from = Math.max(text.indexOf(MARK.between), 0) + 1;
		const plain = writeTokens(quill, story, { ...table, tokens: table.tokens.filter((item) => item.start !== at || isLink(item)) });
		return replaceStoryText(replaceStoryText(plain, story, { start: at + token.length - 1, end: at + token.length }, ''), story, { start: at, end: at + from }, '');
	}
	const plain = { ...quill, characters: formatRuns(quill.characters, base, base + token.length, (fields) => [...plainRun(fields)]) };
	return writeTokens(withoutLayout(plain), story, { ...table, tokens: table.tokens.filter((item) => item.start !== at || isLink(item)) });
}
/** Give a new field the look of the one it replaces. */
export function relook(quill: PubQuill, story: number, at: number, look: readonly PubField[]): PubQuill {
	const token = fieldAt(quill, story, at);
	const base = quill.stories[story]!.start + at;
	const mark = (fields: readonly PubField[]): number | undefined => signedOf(fields, CP.fieldMark);
	return {
		...quill,
		characters: formatRuns(quill.characters, base, base + token.length, (fields) => {
			const own = mark(fields);
			return own === undefined ? [...plainRun(look)] : placeholderRun(look, own);
		}),
	};
}
