/**
 * Filters and sort order of a merge list, applied to records that the caller
 * supplies. Publisher leaves this to the database engine of Office, so these
 * are the rules of that engine for its general sort order: capitals count as
 * small letters, accents count, and hyphens and apostrophes only decide between
 * texts that are the same without them.
 *
 * @module pub/merge-select
 */

import type { PubMailMerge, PubMergeColumn, PubMergeFilter } from './merge-source.js';
import { refusePub } from './refusal.js';

/** What a column of the list holds. The publication does not say it. */
export type PubMergeColumnType = 'text' | 'number' | 'date';
export interface PubMergeSelectOptions {
	/** Types of the columns that are filtered or sorted, by name. A column without one holds text. */
	readonly types?: Readonly<Record<string, PubMergeColumnType>>;
}
type Value = string | Uint8Array | null | undefined;
type Row = Readonly<Record<string, Value>>;

/** Order of the signs, before all digits and letters. The space and other blanks come first. */
const SIGNS = '!"#$%&()*,./:;?@[\\]^_`{|}~¡¦¨¯´¸¿˜‘’‚“”„‹›+<=>±«»×÷¢£¤¥§©¬®°µ¶·…†‡•‰€';
const base = new Intl.Collator('en', { sensitivity: 'base' });
/** Order of the accents: acute, grave, dot above, circumflex, diaeresis, caron, breve, macron, tilde, ring, ogonek, cedilla, double acute, stroke. */
const ACCENTS = '\u0301\u0300\u0307\u0302\u0308\u030c\u0306\u0304\u0303\u030a\u0328\u0327\u030b\u0338';
const accent = new Intl.Collator('en', { sensitivity: 'accent' });
const JOINED: Readonly<Record<string, string>> = { ß: 'ss', æ: 'ae', œ: 'oe', þ: 'th' };
/** Signs that only count between texts that are the same without them, in their order. */
const MINOR = "'-–—";
const IGNORED = /['–—-]/gu;

const unjoined = (text: string): string => text.toLowerCase().replace(/[ßæœþ]/gu, (letter) => JOINED[letter]!);
const isSign = (letter: string): boolean => letter === 'µ' || !/[\p{L}\p{N}\p{M}]/u.test(letter);
function compareLetters(a: string, b: string): number {
	const [first, second] = [isSign(a), isSign(b)];
	if (first !== second) return first ? -1 : 1;
	if (!first) return base.compare(a, b);
	const rank = (letter: string): number => (letter === ' ' ? -2 : /\s/u.test(letter) ? -1 : SIGNS.includes(letter) ? SIGNS.indexOf(letter) : SIGNS.length + letter.codePointAt(0)!);
	return rank(a) - rank(b);
}
function compareAccents(a: readonly string[], b: readonly string[]): number {
	for (const [i, letter] of a.entries()) {
		if (letter === b[i]) continue;
		const [first, second] = [letter, b[i]!].map((item) => item.replace('ø', 'o\u0338').normalize('NFD').slice(1));
		const known = [first!, second!].every((mark) => !mark || (mark.length === 1 && ACCENTS.includes(mark)));
		const difference = known && first !== second ? (first ? ACCENTS.indexOf(first) : -1) - (second ? ACCENTS.indexOf(second) : -1) : accent.compare(letter, b[i]!);
		if (difference) return difference;
	}
	return 0;
}
/** Compare two texts as the database engine does. Blanks at the end do not count. */
export function compareListText(a: string, b: string): number {
	const [left, right] = [a, b].map((text) => unjoined(text.trimEnd()).normalize('NFC'));
	const [x, y] = [left!, right!].map((text) => [...text.replace(IGNORED, '')]);
	for (let i = 0; i < Math.min(x!.length, y!.length); i++) {
		const difference = compareLetters(x![i]!, y![i]!);
		if (difference) return difference;
	}
	return x!.length - y!.length || compareAccents(x!, y!) || compareIgnored(left!, right!);
}
/** The first hyphen or apostrophe that differs decides: the earlier one comes first. */
function compareIgnored(a: string, b: string): number {
	const places = (text: string): number[] => [...text].flatMap((letter, i) => (MINOR.includes(letter) ? [i * MINOR.length + MINOR.indexOf(letter)] : []));
	const [x, y] = [places(a), places(b)];
	for (let i = 0; i < Math.min(x.length, y.length); i++) if (x[i] !== y[i]) return x[i]! - y[i]!;
	return x.length - y.length;
}

const NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/iu;
const DAY = /^(?:(\d{4})-(\d{1,2})-(\d{1,2})|(\d{1,2})\/(\d{1,2})\/(\d{4}))(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/u;
/** A number that orders numbers and moments, or undefined for an empty value. */
function amountOf(value: string, type: 'number' | 'date', column: string): number | undefined {
	const text = value.trim();
	if (!text) return undefined;
	if (type === 'number') return NUMBER.test(text) ? Number(text) : refusePub(`The merge column ${column} holds numbers, not ${JSON.stringify(text.slice(0, 40))}`);
	const found = DAY.exec(text);
	const [year, month, day] = [found?.[1] ?? found?.[6], found?.[2] ?? found?.[4], found?.[3] ?? found?.[5]].map(Number) as [number, number, number];
	const time = [found?.[7], found?.[8], found?.[9]].map((part) => Number(part ?? 0)) as [number, number, number];
	const moment = new Date(0);
	moment.setUTCFullYear(year, month - 1, day);
	if (!found || moment.getUTCMonth() !== month - 1 || moment.getUTCDate() !== day || time[0] > 23 || time[1] > 59 || time[2] > 59)
		refusePub(`The merge column ${column} holds dates such as 2020-01-31 or 1/31/2020, not ${JSON.stringify(text.slice(0, 40))}`);
	return moment.getTime() + ((time[0] * 60 + time[1]) * 60 + time[2]) * 1000;
}

interface Column {
	readonly name: string;
	readonly type: PubMergeColumnType;
}
const orders: Readonly<Partial<Record<PubMergeFilter['comparison'], (difference: number) => boolean>>> = {
	equal: (difference) => difference === 0,
	notEqual: (difference) => difference !== 0,
	lessThan: (difference) => difference < 0,
	greaterThan: (difference) => difference > 0,
	lessThanOrEqual: (difference) => difference <= 0,
	greaterThanOrEqual: (difference) => difference >= 0,
};
const contains = (text: string, part: string): boolean => {
	const [whole, wanted] = [text, part].map((value) => unjoined(value).normalize('NFC'));
	return whole!.includes(wanted!);
};
function testOf({ comparison, value }: PubMergeFilter, { name, type }: Column): (given: string | undefined) => boolean {
	const order = orders[comparison];
	if (comparison === 'isBlank') return (given) => !given?.trim();
	if (comparison === 'isNotBlank') return (given) => Boolean(given?.trim());
	if (!order) {
		const found = (given: string | undefined): boolean => (value ? given !== undefined && contains(given, value) : !given);
		return comparison === 'contains' ? found : (given) => !found(given);
	}
	if (type === 'text') return (given) => order(given === undefined && value ? compareListText('', value) || -1 : compareListText(given ?? '', value));
	const wanted = amountOf(value, type, name);
	if (wanted === undefined) {
		if (comparison !== 'equal' && comparison !== 'notEqual') refusePub(`The filter of the merge column ${name} needs a value`);
		return (given) => (amountOf(given ?? '', type, name) === undefined) === (comparison === 'equal');
	}
	return (given) => {
		const amount = amountOf(given ?? '', type, name);
		return amount !== undefined && order(amount - wanted);
	};
}

/** Records that the publication takes, in its order. */
export function selectRecords<T extends Row>({ filters, sort, columns }: Pick<PubMailMerge, 'filters' | 'sort'> & { readonly columns: readonly PubMergeColumn[] }, records: readonly T[], { types = {} }: PubMergeSelectOptions = {}): T[] {
	if (!Array.isArray(records)) refusePub('Merge records must be a list');
	const given = new Map(Object.entries(types).map(([name, type]) => [name.toLowerCase(), type]));
	for (const [name, type] of given) {
		if (type !== 'text' && type !== 'number' && type !== 'date') refusePub(`The merge column ${name} can hold text, number or date`);
		if (!columns.some((column) => column.name.toLowerCase() === name)) refusePub(`The merge list has no column named ${name}`);
	}
	const columnOf = (name: string): Column => ({ name, type: given.get(name.toLowerCase()) ?? 'text' });
	const rows = records.map((record) => {
		if (typeof record !== 'object' || record === null) refusePub('A merge record must be an object');
		return { record, values: new Map<string, Value>(Object.entries(record as Row).map(([name, value]) => [name.toLowerCase(), value])) };
	});
	type Entry = (typeof rows)[number];
	const read = ({ values }: Entry, name: string): string | undefined => {
		const value = values.get(name.toLowerCase()) ?? undefined;
		return typeof value === 'string' || value === undefined ? value : refusePub(`The merge column ${name} holds a picture, which cannot be filtered or sorted`);
	};
	// Every filter says how it goes together with the next one; "and" binds closer than "or".
	const groups: ((entry: Entry) => boolean)[][] = [[]];
	filters.forEach((filter, i) => {
		const test = testOf(filter, columnOf(filter.column));
		groups.at(-1)!.push((entry) => test(read(entry, filter.column)));
		if (filter.conjunction === 'or' && i < filters.length - 1) groups.push([]);
	});
	const taken = rows.filter((row) => groups.some((group) => group.every((test) => test(row))));
	const keys = sort.map(({ column, descending }) => ({ ...columnOf(column), sign: descending ? -1 : 1 }));
	const sortable = taken.map((entry) => ({ entry, keys: keys.map(({ name, type }) => (type === 'text' ? read(entry, name) : amountOf(read(entry, name) ?? '', type, name))) }));
	const compare = (a: string | number | undefined, b: string | number | undefined): number => {
		if (a === undefined || b === undefined) return Number(b === undefined) - Number(a === undefined);
		return typeof a === 'number' ? a - (b as number) : compareListText(a, b as string);
	};
	return sortable
		.sort((a, b) => {
			for (const [i, { sign }] of keys.entries()) {
				const difference = compare(a.keys[i], b.keys[i]);
				if (difference) return -Math.sign(-difference) * sign;
			}
			return 0;
		})
		.map(({ entry }) => entry.record);
}
