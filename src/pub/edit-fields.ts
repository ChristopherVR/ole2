/**
 * Page numbers and dates that Publisher keeps up to date. A page number is one
 * placeholder character; a date is ordinary text that is written again.
 *
 * @module pub/edit-fields
 */

import { checkRange, formatRuns, placeholderRun, plainRun, replaceStoryText, stored, type TextRange } from './edit-text.js';
import { withoutLayout } from './layout.js';
import { CP } from './text-format.js';
import { signedOf, type PubField } from './fields.js';
import type { PubQuill } from './quill.js';
import { refusePub } from './refusal.js';
import { fieldToken, isLink, readTokens, TOKEN_KIND, writeTokens, type QuillToken, type TokenTable } from './tokens.js';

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

export type PubNewField =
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

/** Put a field at a position of a story. It looks like the text around it. */
export function insertStoryField(quill: PubQuill, story: number, at: number, field: Exclude<PubNewField, { kind: 'merge' }>): PubQuill {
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
	} else refusePub('Unknown kind of field');
	const range: TextRange = { start: at, end: at + text.length };
	let next = replaceStoryText(quill, story, { start: at, end: at }, text);
	if (mark !== undefined) {
		const page = mark;
		next = { ...next, characters: formatRuns(next.characters, start + range.start, start + range.end, (fields) => placeholderRun(fields, page)) };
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
