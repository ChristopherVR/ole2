/**
 * The number each list paragraph shows ([MS-DOC] 2.4.6.3, 2.4.6.4). A list
 * counts through one story; its instances share the count unless one of them
 * gives a level a first number of its own.
 *
 * @module doc-list-numbers
 */
import type { DocFormatParagraph, DocFormatting } from './doc-formatting.js';
import { levelNumber } from './doc-number-formats.js';
import type { DocListLevel, DocLists } from './doc-lists.js';

/** What stands in front of a list paragraph. */
export interface DocListNumber {
	/** List instance, as in {@link DocLists.overrides}; positive also when the paragraph keeps its own indents. */
	readonly ilfo: number;
	/** Level, 0 to 8. */
	readonly level: number;
	/**
	 * The number or bullet with the text around it, such as `2.1.` or `Article IV`, without the tab or space
	 * after it. `undefined` for a number that its format cannot show.
	 */
	readonly text: string | undefined;
	/** Count of the paragraph in its level; `undefined` for a bullet or a level without a number. */
	readonly value: number | undefined;
	readonly isBullet: boolean;
}

/** One paragraph's number with what REF fields need of the levels above it. */
export interface ListPlace extends DocListNumber {
	readonly lsid: number;
	/** Counts of level 0 to its own. */
	readonly counts: readonly number[];
	readonly levels: readonly (DocListLevel | undefined)[];
	/** Language of the paragraph mark, for ordinals and numbers in words. */
	readonly language?: number | undefined;
}

/** Index of the list instance a paragraph property selects, or 0. Negative values keep the paragraph's own indents. */
export function listInstance(ilfo: number | undefined): number {
	const n = Math.abs(ilfo ?? 0);
	return n < 0x7ff ? n : 0;
}

const BULLET = 23, NONE = 255, PADDED = 22;
export const hasNumber = (level: DocListLevel): boolean => level.numberFormat !== BULLET && level.numberFormat !== NONE;

/** The text of a level with the numbers in place. */
export function numberText(place: Pick<ListPlace, 'counts' | 'levels' | 'level' | 'language'>): string | undefined {
	const own = place.levels[place.level];
	if (!own) return undefined;
	if (own.isBullet) {
		const code = own.text.charCodeAt(0);
		// Symbol fonts keep their characters in the private area.
		return own.text ? String.fromCharCode((code & 0xf000) === 0xf000 ? code & 0xfff : code) : '';
	}
	let known = true;
	const text = own.text.replaceAll(/%([1-9])/gu, (_, digit: string) => {
		const at = Number(digit) - 1, level = place.levels[at], count = place.counts[at];
		if (!level || count === undefined || !hasNumber(level)) return '';
		const format = own.legal && level.numberFormat !== PADDED ? 0 : level.numberFormat;
		const number = levelNumber(count, format, place.language);
		known &&= number !== undefined;
		return number ?? '';
	});
	return known ? text : undefined;
}

interface ListState {
	/** Count of the last paragraph per level; `undefined` before the first and after a restart. */
	readonly counts: (number | undefined)[];
	/** What a level that only deeper paragraphs called for shows in them. */
	readonly implied: (number | undefined)[];
	/** First numbers an instance gave to the levels below its first paragraph; the next restart drops them. */
	readonly first: (number | undefined)[];
	/** Instances met so far, and the levels of each whose own first number is used up: it applies once. */
	readonly seen: Set<number>;
	readonly used: Set<number>;
	/** Of the used ones, those that no paragraph has shown, with their level. */
	readonly passed: Map<number, number>;
}

/** Numbers of the list paragraphs of one story, by index. */
export function storyListNumbers(paragraphs: readonly DocFormatParagraph[], lists: DocLists): (ListPlace | undefined)[] {
	const states = new Map<number, ListState>();
	return paragraphs.map((p) => {
		const ilfo = listInstance(p.props.ilfo);
		const instance = ilfo ? lists.overrides[ilfo - 1] : undefined;
		const definition = instance?.definitionIndex === undefined ? undefined : lists.definitions[instance.definitionIndex];
		// The mark that ends a table row shows no number.
		if (!instance || !definition || p.props.tableRowEnd || p.props.innerTableRowEnd) return undefined;
		const level = Math.min(Math.max(p.props.ilvl ?? 0, 0), definition.levels.length - 1);
		const levels = definition.levels.map((l, i) => instance.levels.find((o) => o.level === i)?.definition ?? l).slice(0, level + 1);
		const language = p.markProps.languageId;
		if (p.isDeleted) {
			// Word leaves it out of the count and shows the first numbers of the list.
			const place = { ilfo, level, lsid: definition.lsid, levels, language, counts: levels.map((l) => l.startAt) };
			return { ...place, text: numberText(place), value: hasNumber(levels[level]!) ? levels[level]!.startAt : undefined, isBullet: levels[level]!.isBullet };
		}
		let state = states.get(definition.lsid);
		if (!state) states.set(definition.lsid, (state = { counts: [], implied: [], first: [], seen: new Set(), used: new Set(), passed: new Map() }));
		const { counts, implied, first, seen, used, passed } = state;
		const own = levels[level]!;
		const starts: (number | undefined)[] = [];
		const met = seen.has(ilfo);
		seen.add(ilfo);
		for (const o of instance.levels) {
			const key = ilfo * 9 + o.level;
			if (o.startAt !== undefined && !(o.level <= level ? used.has(key) : met)) starts[o.level] = o.definition?.startAt ?? o.startAt;
			if (o.level > level) continue;
			// A level above that is counting already passes over the first number until it starts again.
			if (o.level < level && counts[o.level] !== undefined && !used.has(key)) passed.set(key, o.level);
			else if (o.level === level) passed.delete(key);
			if (o.level === level || !o.definition || counts[o.level] === undefined) used.add(key);
		}
		counts[level] = starts[level] ?? (counts[level] === undefined ? first[level] ?? own.startAt : counts[level]! + 1);
		implied[level] = undefined;
		for (let i = 0; i < level; i++) {
			if (counts[i] !== undefined) continue;
			// Word counts on from the instance's own first number, but shows that of the list.
			counts[i] = starts[i] ?? levels[i]!.startAt;
			implied[i] = first[i] ?? definition.levels[i]!.startAt;
		}
		// Deeper levels start again, unless theirs goes on after this one.
		definition.levels.forEach((l, i) => {
			if (i <= level) return;
			if (!(l.noRestart && level >= l.restartLimit)) counts[i] = implied[i] = undefined;
			// One that goes on stands before its first number from here.
			else counts[i] ??= l.startAt - 1;
			if (starts[i] !== undefined && !l.noRestart) counts[i] = implied[i] = undefined;
			// A level the instance replaces restarts at that level's first number.
			for (const [key, at] of passed) if (at === i && counts[i] === undefined && passed.delete(key)) used.delete(key);
			first[i] = starts[i] ?? instance.levels.find((o) => o.level === i)?.definition?.startAt;
		});
		const place = { ilfo, level, lsid: definition.lsid, levels, language, counts: counts.slice(0, level + 1).map((n, i) => implied[i] ?? n!) };
		return { ...place, text: numberText(place), value: hasNumber(own) ? counts[level] : undefined, isBullet: own.isBullet };
	});
}

const cache = new WeakMap<DocFormatting, ReadonlyMap<number, ListPlace>>();

/** Numbers of all list paragraphs by the CP they start at, in text order. */
export function listPlaces(formatting: DocFormatting): ReadonlyMap<number, ListPlace> {
	let places = cache.get(formatting);
	if (!places) {
		const found = new Map<number, ListPlace>();
		for (const paragraphs of Object.values(formatting.stories)) {
			storyListNumbers(paragraphs, formatting.lists).forEach((place, i) => { if (place) found.set(paragraphs[i]!.cpStart, place); });
		}
		cache.set(formatting, (places = found));
	}
	return places;
}

/** The part of a number that callers see. */
export const listNumber = (place: ListPlace | undefined): DocListNumber | undefined =>
	place && Object.freeze({ ilfo: place.ilfo, level: place.level, text: place.text, value: place.value, isBullet: place.isBullet });

/** Literal text of a level as `\t` leaves it: digits and punctuation. */
const isDelimiter = (ch: string) => /[0-9!-/:-@[-`{-~]/u.test(ch);

/**
 * A number as a REF field shows it. `from` is the first level to include: its
 * own level for `\n`, 0 for `\w`. The text of a level already holds the
 * levels its placeholders name, so those are not repeated in front of it.
 */
export function referenceNumber(place: ListPlace, from: number, numbersOnly: boolean): string | undefined {
	let out = '';
	for (let level = place.level; level >= 0;) {
		let own = place.levels[level]!;
		if (numbersOnly) own = { ...own, text: own.isBullet ? '' : own.text.replaceAll(/%[1-9]|[^%]|%/gu, (part) => (/^%[1-9]$/u.test(part) || isDelimiter(part) ? part : '')) };
		const text = own.isBullet && numbersOnly ? '' : numberText({ ...place, levels: place.levels.map((l, i) => (i === level ? own : l)), level });
		if (text === undefined) return undefined;
		out = text + out;
		const named = own.isBullet ? [] : [...own.text.matchAll(/%([1-9])/gu)].map((m) => Number(m[1]) - 1);
		level = Math.min(level, ...named) - 1;
		if (level < from) break;
	}
	return out.replace(/\.+$/u, '') || (numbersOnly ? '0' : '');
}

const WRITTEN = new Set([5, 6, 7]);
/**
 * The number of a heading as page numbers with a chapter show it: from the first to the last number of its
 * text, with ordinals and words as digits. Empty for a text without numbers.
 */
export function chapterText(place: ListPlace): string | undefined {
	const own = place.levels[place.level], text = own && /%[1-9](?:[^]*%[1-9])?/u.exec(own.text)?.[0];
	if (!own || !text) return '';
	const levels = place.levels.map((l, i) => l && { ...l, ...(i === place.level && { text }), ...(WRITTEN.has(l.numberFormat) && { numberFormat: 0 }) });
	return numberText({ ...place, levels });
}

/** First level in which two numbers of a list differ, at most the last level of `place`. */
export function firstDifference(place: ListPlace, other: ListPlace | undefined): number {
	if (!other) return 0;
	let level = 0;
	while (level < place.level && place.counts[level] === other.counts[level]) level++;
	return level;
}
