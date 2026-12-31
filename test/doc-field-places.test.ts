import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { indexOrder, languageCode } from '../src/doc-index-order.js';
import { fontKerning } from '../src/doc-font-kerning.js';
import { estimatedWidth } from '../src/doc-edit-field-entries.js';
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
			.toEqual([1033, 1062, 3079, 3082, 2052, 1028, undefined]);
	});
	it('knows what it cannot sort', () => {
		// The order of strokes in mainland China, a reading that KS X 1001 does not have, and a character that Word puts elsewhere than CLDR.
		expect(indexOrder(2052)!.knows(['a', '汉'])).toBe(false);
		expect(indexOrder(1042)!.knows(['漢', '趕'])).toBe(false);
		expect(indexOrder(1028)!.knows(['漢', '響'])).toBe(false);
		// Hangul stands among the Chinese characters.
		expect(indexOrder(1041)!.knows(['漢', '한'])).toBe(false);
		expect(indexOrder(1028)!.knows(['漢', '한'])).toBe(false);
		expect(indexOrder(1041)!.knows(['漢', 'かな'])).toBe(true);
	});
});

describe('Chinese characters in an index', () => {
	// `heading: entries` as Word 16 showed them.
	it.each([
		[1028, 'Ａ: apple / 一劃: 一 / 二劃: 丁 了 人 / 三劃: 三 上海 口 大 山 / 四劃: 中 水 / 五劃: 北京 / 符號: 电 / 六劃: 地 行 / 符號: 张 / 八劃: 長城 / 九劃: 重庆 音樂 / 十一劃: 得 都 / 十二劃: 單 曾 / 十四劃: 漢字 銀行 / 十六劃: 學校 龍'],
		[1042, 'Ａ: apple / ㄱ: 口 / ㄷ: 單 大 都 得 / ㄹ: 了 龍 / ㅂ: 北京 / ㅅ: 山 三 上海 水 / ㅇ: 銀行 音樂 人 一 / ㅈ: 長城 丁 中 曾 地 / ㅎ: 學校 漢字 行'],
		[2052, '符号: $5 / Ａ: apple / 符号: エ'],
	])('sorts and heads them in language %s', (id, shown) => {
		const order = indexOrder(id)!, wanted = shown.split(' / ').map((x) => x.split(': ')).flatMap(([h, list]) => list!.split(' ').map((e) => [h, e]));
		const entries = wanted.map(([, e]) => e!), sorted = [...entries].reverse().sort(order.compare);
		expect(order.knows(entries)).toBe(true);
		let current: string | undefined;
		expect(sorted.map((e) => [(current = order.letter(e, current)), e])).toEqual(wanted);
	});
});

describe('the width of numbers', () => {
	// The tab stop Word 16 set behind each number: 240 twips after it.
	it.each<[string, number, number, number, string, number]>([
		['arial', 0, 0, 10.5, 'ц’Β.', 605],
		['cambria', 0, 0, 18.5, 'Ґ—Я.', 1105],
		['times new roman', 0, 0, 16.0, '„№ου.', 1086],
		['bell mt', 0, 0, 22.5, '§.', 549],
		['arial', 1, 1, 14.5, 'џρг.', 828],
		['cambria', 0, 0, 20.5, 'уı.', 645],
		['century', 1, 0, 13.5, 'Ыø«Ν.', 1064],
		['goudy old style', 1, 0, 21.0, 'Æ–ø.', 1175],
		['impact', 0, 1, 23.5, 'ÆнЭ.', 1162],
		['lucida console', 1, 0, 16.0, '·«–.', 1012],
		['rockwell', 1, 0, 11.5, '‘“.', 540],
		['times new roman', 0, 0, 16.0, 'р’Т.', 782],
		['segoe ui light', 1, 0, 23.5, 'иτ.', 833],
		['lucida console', 0, 1, 14.5, 'ß’.', 764],
		['goudy old style', 0, 1, 22.5, 'œ«”œ.', 1220],
		['cambria', 0, 0, 16.5, 'CøD‘·.', 1053],
		['Helvetica', 0, 0, 22.0, 'Wi-7', 1144], ['Times', 0, 0, 19.0, 'Mx.3', 1053],
	])('knows the width of a number in %s %i %i %d: %s', (fontName, bold, italic, sizePt, text, at) => {
		const font = { fontName, bold: bold === 1, italic: italic === 1, sizePt, kerning: false };
		expect(fontWidth(text, fontName, font.bold, font.italic)).toBeDefined();
		expect(Math.abs(estimatedWidth(text, font) + 240 - at)).toBeLessThan(1.1);
	});
	it('does not know letters a font does not have', () => {
		expect([fontWidth('Ж', 'Bell MT', false, false), fontWidth('α', 'Rockwell', false, false), fontWidth('漢', 'Arial', false, false), fontWidth('A', 'SimSun', true, false), fontWidth('A', 'constructor', false, false)])
			.toEqual([undefined, undefined, undefined, undefined, undefined]);
	});
	it('knows the widths of usual fonts', () => {
		expect(fontWidth('1.1', 'Arial', false, false)).toBeCloseTo(1.39, 2);
		expect(fontWidth('MM', 'Courier New', true, false)).toBeCloseTo(1.2, 2);
		expect(fontWidth('\u00c9', 'arial', false, false)).toBe(fontWidth('E', 'Arial', false, false));
		expect(fontWidth('1', 'Unheard Of', false, false)).toBeUndefined();
		expect(fontWidth('\u4e00', 'Arial', false, false)).toBeUndefined();
	});
	it('knows the kerning of usual fonts', () => {
		const at = (text: string, font: string) => Math.round(fontKerning(text, font, false, false) * 2048);
		// The kern feature of the font wins over its older table, and leaves pairs with a hyphen alone.
		expect([at('AV', 'Times New Roman'), at('V-', 'Times New Roman'), at('T.', 'palatino linotype')]).toEqual([-264, 0, -75]);
		// Without the feature the table counts, with its hyphens.
		expect(at('V-', 'Garamond')).toBeLessThan(0);
		expect(at('T;', 'Tahoma')).toBeLessThan(0);
		expect([at('AV', 'Georgia'), at('AV', 'Unheard Of'), at('A', 'Arial'), at('', 'Arial'), at('\u4e00V', 'Arial')]).toEqual([0, 0, 0, 0, 0]);
		// Letters with accents have pairs in some fonts only.
		expect([at('V\u00c0', 'Arial'), at('V\u00c0', 'Calibri')]).toEqual([0, at('VA', 'Calibri')]);
	});
	it('places the tab stop after a number as Word 16 did where letters are kerned', () => {
		const stops = (src: EditSource) => src.paragraphs.filter((p) => /^toc \d$/iu.test(src.formatting.styles[p.style]?.name ?? ''))
			.map((p) => [src.ctx.text.slice(p.cpStart, p.cpEnd).match(/([^\t\u0014]*)\t/u)?.[1], p.props.tabs?.[0]?.positionTwips]);
		const bytes = fixture('toc-kerning.doc'), src = openEditSource(bytes), wanted = stops(src);
		expect(wanted).toHaveLength(12);
		// Every line has to be made again: without a change Word's own table stays.
		const d = new DocDocument(bytes);
		for (const p of src.paragraphs.filter((x) => /^heading/iu.test(src.formatting.styles[x.style]?.name ?? '')).reverse()) d.replaceRange(p.cpStart, p.cpStart + 4, 'Other');
		const again = new DocDocument(d.getBytes());
		expect(d.updateFields({ kinds: ['TOC'], layout: { pageNumber: () => 1 } }).filter((u) => u.status === 'updated')).toHaveLength(1);
		const now = stops(openEditSource(d.getBytes()));
		expect(now.map(([number]) => number)).toEqual(wanted.map(([number]) => number));
		now.forEach(([number, at], i) => expect(Math.abs(Number(at) - Number(wanted[i]![1])), String(number)).toBeLessThanOrEqual(1));
		const asked: (boolean | undefined)[] = [];
		again.updateFields({ kinds: ['TOC'], layout: { pageNumber: () => 1, measureText: (_, font) => { asked.push(font.kerning); return 400; } } });
		expect(asked).toEqual([...Array<boolean>(8).fill(true), ...Array<boolean>(4).fill(false)]);
	});
});
