/**
 * Entries of an INDEX field from the XE fields of the document, sorted and
 * grouped as Word 16 does (ECMA-376 part 1, 17.16.5.25 and 17.16.5.75).
 *
 * @module doc-edit-index
 */
import { append, appendRich, inTable, NO_FORMAT, richText } from './doc-edit-field-content.js';
import type { FieldContent, RichText, VisibleCharacter } from './doc-edit-field-content.js';
import { columnWidth, EDGE, entryArgument, entryText, documentPlace, hasTabs, message, entryPage, pageText, sectionAt, tabStops, unescaped } from './doc-edit-field-entries.js';
import { concatBytes, prl, prl16 } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';
import type { EntrySource } from './doc-edit-toc.js';
import type { ParsedField } from './doc-field-code.js';
import { skip } from './doc-field-format.js';
import { indexOrder } from './doc-index-order.js';
import type { DocField } from './doc-objects-types.js';
import { unlistedFields } from './doc-unlisted-fields.js';

const INDEX_STYLE = 10, HEADING_STYLE = 33;
const DEEPEST = 9;
const KNOWN = new Set([...'bcdefghklprsz']);
const KEEP_WITH_NEXT = prl(0x2406, 1);

/** An entry with those below it. */
interface Node {
	readonly text: string;
	readonly key: string;
	readonly look: RichText;
	readonly pages: RichText[];
	readonly notes: RichText[];
	readonly children: Map<string, Node>;
}

const node = (text: string, key: string, look: RichText): Node => ({ text, key, look, pages: [], notes: [], children: new Map() });

/** Without the spaces at both ends. */
const trimmed = (list: readonly VisibleCharacter[]): VisibleCharacter[] => {
	const shown = (c: VisibleCharacter) => c.ch !== ' ';
	const start = list.findIndex(shown);
	return start < 0 ? [] : list.slice(start, list.length - [...list].reverse().findIndex(shown));
};

/** Split at colons that are not escaped; what follows a semicolon is the text to sort by. */
function parts(argument: readonly VisibleCharacter[]): { characters: VisibleCharacter[]; key: string }[] {
	const split = (list: readonly VisibleCharacter[], at: string) => {
		const out: VisibleCharacter[][] = [[]];
		list.forEach((c, i) => {
			if (c.ch === at && !(i > 0 && list[i - 1]!.ch === '\\')) out.push([]);
			else out.at(-1)!.push(c);
		});
		return out;
	};
	const levels = split(argument, ':').map(trimmed);
	// A colon with nothing after it belongs to the text.
	if (levels.length > 1 && !levels.at(-1)!.length) {
		levels.pop();
		levels.at(-1)!.push(argument.filter((c) => c.ch === ':').at(-1)!);
	}
	return levels.map((level) => {
		const [shown = [], key] = split(level, ';');
		const characters = unescaped(shown);
		return { characters, key: key?.length ? unescaped(key).map((c) => c.ch).join('') : characters.map((c) => c.ch).join('') };
	});
}

/** An XE field. `shown` gives the page of the entry. */
interface Mark {
	readonly field: Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>;
	readonly place: number;
	readonly shown: () => ReturnType<typeof pageText>;
}

const ENTRY_STORIES = new Set(['main', 'textboxes', 'footnotes', 'endnotes']);
const DOP = 31;
/** Endnotes stand at the end of the document, not of their section ([MS-DOC] DopBase.epc). */
function endnotesLast(src: EditSource): boolean {
	const { fc, lcb } = src.ctx.pair(DOP);
	return lcb < 55 || (src.ctx.table[fc + 54]! & 3) === 3;
}

/** The entries of the main text, its boxes and its notes, by section and page. On one page the main text comes first. */
function marksInOrder(source: EntrySource, limits: { readonly cpStart: number; readonly cpEnd: number } | undefined): Mark[] {
	const { src, layout } = source;
	const last = src.structure.sections.length - 1, atEnd = endnotesLast(src);
	const pageAt = (cp: number, place: number) => layout && entryPage(src, { pageNumber: (x) => layout.pageNumber(source.origin(x)) }, cp, place);
	const inside = (cp: number) => !limits || (cp >= limits.cpStart && cp < limits.cpEnd);
	const marks = [...src.fields, ...unlistedFields(src)].flatMap((field) => {
		const story = src.ctx.storyOf(field.cpBegin) ?? '';
		if (!/^\s*XE\b/iu.test(field.instruction) || !ENTRY_STORIES.has(story)) return [];
		const place = documentPlace(src, field.cpBegin);
		if (place === undefined || !inside(place)) return [];
		let known: ReturnType<typeof pageText> | null = null;
		const shown = () => {
			if (known === null) known = pageAt(field.cpBegin, place);
			return known;
		};
		const own = src.structure.sections.findIndex((s) => place >= s.start && place < s.end);
		return [{ field, place, shown, story, section: story === 'endnotes' && atEnd ? last : own < 0 ? last : own }];
	});
	// Only text that is not in the order of the pages needs them.
	const mixed = marks.some((m) => m.story !== 'main') && layout !== undefined;
	const found = mixed ? marks.map((m) => ({ ...m, number: m.shown()?.number })) : marks.map((m) => ({ ...m, number: undefined }));
	// Notes count for a part of the document when they stand on its pages.
	const ends = limits && mixed && [limits.cpStart, Math.max(limits.cpStart, limits.cpEnd - 1)].map((cp) => ({ section: src.structure.sections.findIndex((s) => cp >= s.start && cp < s.end), number: pageAt(cp, cp)?.number }));
	type Found = (typeof found)[number];
	const order = (a: Pick<Found, 'section' | 'number'>, b: Pick<Found, 'section' | 'number'>) => a.section - b.section || (a.number === undefined || b.number === undefined ? 0 : a.number - b.number);
	return found.filter((m) => !ends || !m.story.endsWith('notes') || (order(m, ends[0]!) >= 0 && order(m, ends[1]!) <= 0))
		.sort((a, b) => order(a, b) || Number(a.story !== 'main') - Number(b.story !== 'main') || a.place - b.place || a.field.cpBegin - b.field.cpBegin);
}

/** Sort and lay out the entries. `columns` is the count a `\c` switch asks for. */
export function indexContent(source: EntrySource, f: DocField, p: ParsedField, language: number): { content: FieldContent; columns: number | undefined } {
	const { src, layout } = source;
	const { switches } = p;
	for (const key of switches.keys()) if (!KNOWN.has(key)) skip('unsupported-switch');
	if (f.story !== 'main') return { content: message('Error! Index not allowed in footnote, endnote, header, footer, or comment.'), columns: undefined };
	const order = indexOrder(switches.has('z') ? Number(switches.get('z')) : language) ?? skip('unsupported-language');
	const limits = switches.has('b') ? src.bookmarks.find((b) => b.name.toLowerCase() === (switches.get('b') ?? '').toLowerCase()) ?? skip('missing-bookmark') : undefined;
	const type = (switches.get('f') || '').toUpperCase();
	const letters = switches.has('p') ? /^\s*([!a-z])\s*-{1,2}\s*([a-z])\s*$/iu.exec(switches.get('p')!) ?? skip('unsupported-switch') : undefined;
	const plain = concatBytes([prl(0x0875, 1), prl16(0x486d, 0x400), prl16(0x486e, 0x400)]);

	const root = node('', '', richText());
	/** The page of `cp`, in the format of the section the entry is in. */
	const page = (cp: number, place: number) => {
		if (!layout) return skip('no-layout');
		return (pageText(src, { pageNumber: (x) => layout.pageNumber(source.origin(x)) }, cp, place) ?? skip('no-page-number'));
	};
	const sequence = switches.get('s'), divider = switches.get('d') ?? '-';
	/** The number of the chapter, or whatever a SEQ field counts, before the page. It stays 0 in notes and boxes. */
	const chapter = (cp: number) => (sequence === undefined ? '' : `${src.ctx.storyOf(cp) === 'main' ? source.sequence(sequence, cp) : 0}${divider}`);
	const between = switches.get('g') ?? '\u2013';
	for (const { field, place, shown } of marksInOrder(source, limits)) {
		const entry = source.parse(field);
		if ((entry.switches.get('f') || '').toUpperCase() !== type) continue;
		const levels = parts(entryArgument(src, field));
		if (levels.length > DEEPEST) skip('too-many-levels');
		if (!levels[0]!.characters.length) continue;
		let at = root;
		for (const { characters, key } of levels) {
			const text = characters.map((c) => c.ch).join('');
			if (/[\u0000-\u001d]/u.test(text)) skip('unsupported-content');
			// Entries that differ in the text to sort by stay apart.
			const id = `${text}\u0000${key}`;
			let next = at.children.get(id);
			if (!next) at.children.set(id, (next = node(text, key, entryText(src, characters, false, plain))));
			at = next;
		}
		if (entry.switches.has('t')) {
			const text = entry.switches.get('t')!;
			if (!at.notes.some((n) => n.text === text)) at.notes.push(append(richText(), text, plain));
			continue;
		}
		const own = () => `${chapter(field.cpBegin)}${(shown() ?? skip('no-page-number')).text}`;
		const look = concatBytes([plain, ...(entry.switches.has('b') ? [prl(0x0835, 1), prl(0x085c, 1)] : []), ...(entry.switches.has('i') ? [prl(0x0836, 1), prl(0x085d, 1)] : [])]);
		const text = richText();
		if (entry.switches.has('r')) {
			const b = src.bookmarks.find((x) => x.name.toLowerCase() === (entry.switches.get('r') ?? '').toLowerCase()) ?? skip('missing-bookmark');
			if (src.ctx.storyOf(b.cpStart) !== 'main') {
				append(text, 'Error! Not a valid bookmark in entry on page ', concatBytes([plain, prl(0x0835, 1), prl(0x085c, 1)]));
				append(text, own(), plain);
			} else {
				const from = page(b.cpStart, b.cpStart).text, to = page(Math.max(b.cpStart, b.cpEnd - 1), Math.max(b.cpStart, b.cpEnd - 1)).text;
				append(text, `${chapter(b.cpStart)}${from === to ? from : `${from}${between}${to}`}`, look);
			}
		} else append(text, own(), look);
		// The same page counts once, unless another one stands between.
		if (at.pages.at(-1)?.text !== text.text) at.pages.push(text);
	}

	const checked = (n: Node): void => { for (const x of n.children.values()) { if (!order.knows(x.key)) skip('unsupported-language'); checked(x); } };
	checked(root);
	const sorted = (n: Node) => [...n.children.values()].sort((a, b) => order.compare(a.key, b.key));
	// The letters of `\p` compare without their case and accents.
	const top = sorted(root).filter((n) => !letters || within(n.key, letters[1]!, letters[2]!));
	const columns = switches.has('c') ? Number(switches.get('c')) : undefined;
	if (columns !== undefined && (!Number.isInteger(columns) || columns < 1 || columns > 9)) skip('bad-instruction');
	// Word makes no sections in a table, and says this instead.
	if (!top.length || (columns !== undefined && inTable(src, f.cpBegin))) return { content: message('No index entries found.'), columns: undefined };

	const first = switches.get('e'), between2 = switches.get('l') ?? ', ';
	const describe = (n: Node): RichText => {
		const out = appendRich(richText(), n.look);
		n.pages.forEach((x, i) => { append(out, i ? between2 : first ?? ', ', plain); appendRich(out, x); });
		n.notes.forEach((x, i) => { append(out, n.pages.length || i ? between2 : first ?? switches.get('k') ?? '. ', plain); appendRich(out, x); });
		return out;
	};
	const width = columnWidth(sectionAt(src, f.cpBegin), columns);
	const paragraphs: FieldContent['paragraphs'] = [];
	const add = (sti: number, text: RichText, extra: Uint8Array = NO_FORMAT) => {
		const istd = source.style(sti);
		append(text, '\r', plain);
		paragraphs.push({ ...text, istd, grpprl: concatBytes([extra, hasTabs(src, istd) ? NO_FORMAT : tabStops([{ at: width - EDGE, kind: 'leader' }])]) });
	};
	// The first letter A of the heading stands for the letter; other letters alone make an empty heading.
	const template = switches.get('h');
	const heading = template !== undefined && /\p{L}/u.test(template) && !/a/iu.test(template) ? ' ' : template;
	if (heading !== undefined && heading.replace(/a/iu, '').match(/\p{L}/u)) skip('unsupported-switch');
	let letter: string | undefined;
	for (const n of top) {
		const own = heading === undefined ? undefined : order.letter(n.key, letter) ?? skip('unsupported-language');
		if (heading !== undefined && own !== undefined && own !== letter) add(HEADING_STYLE, append(richText(), heading.replace(/a/iu, () => own), plain), KEEP_WITH_NEXT);
		letter = own;
		if (switches.has('r')) {
			const line = richText();
			const run = (x: Node) => { if (line.text) append(line, '; ', plain); appendRich(line, describe(x)); sorted(x).forEach(run); };
			run(n);
			add(INDEX_STYLE, line);
			continue;
		}
		const walk = (x: Node, level: number) => { add(INDEX_STYLE + level, describe(x)); for (const child of sorted(x)) walk(child, level + 1); };
		walk(n, 0);
	}
	return { content: { paragraphs, tail: richText() }, columns };
}

function within(key: string, from: string, to: string): boolean {
	// An exclamation mark stands for what comes before the letters.
	if (from === '!' && !/^\p{L}/u.test(key)) return true;
	const letter = (key.normalize('NFD').match(/[a-z]/iu)?.[0] ?? '').toLowerCase();
	return key.normalize('NFD').search(/[a-z]/iu) === 0 && (from === '!' || letter >= from.toLowerCase()) && letter <= to.toLowerCase();
}
