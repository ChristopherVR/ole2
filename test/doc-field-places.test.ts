import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { indexOrder, languageCode } from '../src/doc-index-order.js';
import { fontWidth } from '../src/doc-font-widths.js';
import { createDoc, DocDocument } from '../src/index.js';
import { openEditSource } from '../src/doc-edit-source.js';
import type { EditSource } from '../src/doc-edit-source.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`fixtures/doc/${name}`, import.meta.url)));
const json = <T>(name: string) => JSON.parse(new TextDecoder().decode(fixture(name))) as T;

/** Pages Word gave the paragraphs of the main text and the footnotes. The endnotes stand on the last one. */
function layoutOf(src: EditSource, name: string) {
	const pages = json<[story: number, at: number, page: number][]>(`${name}.json`);
	return {
		pageNumber(cp: number) {
			const story = src.ctx.storyOf(cp), of = (n: number) => pages.filter((p) => p[0] === n).map((p) => p[2]);
			if (story === 'endnotes') return of(1).at(-1);
			if (story !== 'main' && story !== 'footnotes') return undefined;
			// By the count of paragraphs: links without their data characters are shorter.
			return of(story === 'main' ? 1 : 2)[src.paragraphs.filter((p) => src.ctx.storyOf(p.cpStart) === story).findIndex((p) => cp < p.cpEnd)];
		},
	};
}

/** Tables of contents and indexes with the styles and tab stops of their paragraphs; bookmarks have other names each time. */
function tables(src: EditSource) {
	return src.fields.filter((f) => /^\s*(?:TOC|INDEX)/u.test(f.instruction)).map((f) => ({
		instruction: f.instruction.trim(), story: f.story,
		paragraphs: src.paragraphs.filter((p) => p.cpEnd > f.cpSeparator! && p.cpStart <= f.cpEnd).map((p) => ({
			text: src.ctx.text.slice(Math.max(p.cpStart, f.cpBegin), Math.min(p.cpEnd, f.cpEnd)).replaceAll(/_Toc\d+/gu, '_Toc').replaceAll('\u0001', ''),
			style: src.formatting.styles[p.style]?.name, tabs: p.props.tabs, inTable: p.props.inTable, depth: p.props.tableDepth,
		})),
	}));
}

/** Rename a heading. */
function rename(d: DocDocument, from: string, to: string): void {
	const src = openEditSource(d.getBytes());
	const p = src.paragraphs.find((x) => src.formatting.styles[x.style]?.name === 'Heading 1' && src.ctx.text.startsWith(from, x.cpStart))!;
	d.replaceRange(p.cpStart, p.cpStart + from.length, to);
}

describe('tables of contents and indexes in all places', () => {
	it.each(['field-places', 'field-chapters'])('builds those of %s as Word 16 did', (name) => {
		const bytes = fixture(`${name}.doc`), src = openEditSource(bytes), wanted = tables(src);
		expect(wanted.length).toBeGreaterThan(1);
		const d = new DocDocument(bytes);
		// Other entries first, so that every table has to change.
		const old = new Set(wanted.map((t) => t.instruction));
		rename(d, 'One', 'Uno');
		const first = d.updateFields({ kinds: ['TOC', 'INDEX'], layout: layoutOf(openEditSource(d.getBytes()), name) });
		expect(first.filter((u) => u.status === 'skipped' && u.reason !== 'not-selected')).toEqual([]);
		expect(first.filter((u) => u.status === 'updated').length).toBeGreaterThan(0);
		rename(d, 'Uno', 'One');
		d.updateFields({ kinds: ['TOC', 'INDEX'], layout: layoutOf(openEditSource(d.getBytes()), name) });
		const now = tables(openEditSource(d.getBytes()));
		expect(now.filter((t) => old.has(t.instruction))).toEqual(wanted);
	});
});

describe('the order of an index', () => {
	const { entries, languages } = json<{ entries: string[]; languages: Record<string, { order: string; headings: string }> }>('index-orders.json');
	it.each(Object.keys(languages))('sorts and heads entries in language %s as Word 16 did', (id) => {
		const order = indexOrder(Number(id))!, { order: wanted, headings } = languages[id]!;
		const known = wanted.match(/../gu)!.map((x) => entries[Number.parseInt(x, 36)]!);
		expect([...entries].sort(order.compare)).toEqual(known);
		const own: string[] = [];
		for (const e of known) { const letter = order.letter(e, own.at(-1))!; if (letter !== own.at(-1)) own.push(letter); }
		expect(own.join('|')).toBe(headings);
	});

	it('finds the code of a language tag', () => {
		expect([languageCode('en-US'), languageCode('lv'), languageCode('de-AT'), languageCode('es'), languageCode('zh-CN'), languageCode('zh-TW'), languageCode('xx')])
			.toEqual([1033, 1062, 3079, 3082, undefined, 1028, undefined]);
		expect(indexOrder(2052)).toBeUndefined();
	});
	it('knows what it cannot sort', () => {
		expect(indexOrder(1042)!.knows('漢')).toBe(false);
		expect(indexOrder(1041)!.knows('漢')).toBe(true);
		expect(indexOrder(1028)!.letter('漢')).toBeUndefined();
	});
});

describe('the width of numbers', () => {
	it('knows the widths of usual fonts', () => {
		expect(fontWidth('1.1', 'Arial', false, false)).toBeCloseTo(1.39, 2);
		expect(fontWidth('MM', 'Courier New', true, false)).toBeCloseTo(1.2, 2);
		expect(fontWidth('\u00c9', 'arial', false, false)).toBe(fontWidth('E', 'Arial', false, false));
		expect(fontWidth('1', 'Unheard Of', false, false)).toBeUndefined();
		expect(fontWidth('\u4e00', 'Arial', false, false)).toBeUndefined();
	});
});
