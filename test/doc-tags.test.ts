import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createDoc, DocDocument } from '../src/index.js';
import { openEditSource, writeEdit } from '../src/doc-edit-source.js';
import { compareWords } from '../src/doc-word-sort.js';

const PLACES = 'urn:example:places';
const reopen = (d: DocDocument) => new DocDocument(d.getBytes());
const texts = (d: DocDocument) => d.paragraphs.map((p) => p.text);
const smart = (d: DocDocument) => d.smartTags.map((t) => [t.name, t.text, Object.fromEntries(t.attributes.map((a) => [a.name, a.value]))]);
const pair = (bytes: Uint8Array, index: number) => {
	const { ctx } = openEditSource(bytes), at = ctx.pair(index);
	return { ...at, bytes: ctx.table.slice(at.fc, at.fc + at.lcb) };
};

function source(): DocDocument {
	const d = createDoc();
	d.replaceRange(0, 0, 'We meet in Paris near the river Seine today.\rSecond paragraph.\rThird one.');
	return d;
}

/** The document Word 16 read back with these four tags, attributes and nesting. */
function tagged(): DocDocument {
	const d = source();
	d.addSmartTag(11, 16, { namespace: PLACES, name: 'City', attributes: [{ name: 'country', value: 'France' }, { name: 'kind', value: 'capital ü ł co-op' }, { name: 'co-op', value: 'coop' }] });
	d.addSmartTag(26, 37, { namespace: PLACES, name: 'River', attributes: [{ name: 'co', value: "can't" }, { name: 'n-1', value: '10' }] });
	d.addSmartTag(32, 37, { namespace: PLACES, name: 'City', attributes: [{ name: 'country', value: 'France' }] });
	d.addSmartTag(21, 43, { namespace: 'urn:example:other', name: 'place' });
	return d;
}

describe('smart tags', () => {
	it('adds, lists and removes them, also after edits and compaction', () => {
		const d = tagged();
		const all = [
			['City', 'Paris', { country: 'France', kind: 'capital ü ł co-op', 'co-op': 'coop' }], ['place', ' the river Seine today', {}],
			['River', 'river Seine', { co: "can't", 'n-1': '10' }], ['City', 'Seine', { country: 'France' }],
		];
		expect(smart(reopen(d))).toEqual(all);
		const small = reopen(d);
		small.compact();
		expect(smart(small)).toEqual(all);
		const river = d.smartTags[2]!;
		d.replaceRange(0, 2, 'They');
		expect([river.text, river.cpStart, river.namespace]).toEqual(['river Seine', 28, PLACES]);
		river.remove();
		expect(() => river.text).toThrow('stale-tag');
		expect(smart(reopen(d)).map(([name]) => name)).toEqual(['City', 'place', 'City']);
		for (const t of d.smartTags) t.remove();
		expect([114, 115, 117, 118].map((i) => pair(d.getBytes(), i).lcb)).toEqual([0, 0, 0, 0]);
		expect(texts(d)[0]).toBe('They meet in Paris near the river Seine today.');
	});

	it('writes what Word needs to load them', () => {
		const bytes = tagged().getBytes();
		// Word reads the properties right after the limits, and only when the document properties say so.
		const limits = pair(bytes, 117);
		expect(pair(bytes, 118).fc).toBe(limits.fc + limits.lcb);
		expect(pair(bytes, 31).bytes[548]! & 8).toBe(8);
	});

	it('refuses what Word would drop', () => {
		const d = tagged();
		const before = d.getBytes();
		const add = (start: number, end: number, name: string, value?: string) => () => d.addSmartTag(start, end, { namespace: PLACES, name, ...(value === undefined ? {} : { attributes: [{ name: 'x', value }] }) });
		expect(add(14, 20, 'City')).toThrow('tags-overlap');
		expect(add(3, 3, 'City')).toThrow('invalid-range');
		expect(add(0, 2, 'two words')).toThrow('invalid-tag');
		expect(add(0, 2, 'City', 'FRANCE')).toThrow('tag-text-case');
		expect(add(0, 2, 'City', 'ភ្នំពេញ')).toThrow('unsupported-tag-text');
		expect(add(0, 2, 'City', '佐々木')).toThrow('unsupported-tag-text');
		expect(add(0, 2, 'City', '')).toThrow('invalid-tag');
		expect(d.getBytes()).toEqual(before);
	});

	it('sorts like Windows', () => {
		// Order in which Word 16 stored these strings.
		const word = [' q', '_q', '’q', '£q', '+q', '…q', '1', '10', '-10', '100', '2', '9', "'a", 'aangstrom', 'æther', 'Ångström', 'cane', 'cant', "can't", 'coop', 'co-op', 'cooperate', 'co-operate', 'cote', 'coté', 'côte', 'côté', 'm m', 'mm', "m'm", 'm-m', 'mßm', 'na', 'ñandu', 'nz', 'øre', 'q', "'q", '-q', 'Straße', 'ÿ', 'zebra', 'zena', 'žena', 'ελλάδα', 'Ώρα', 'алфавит', 'ёж', 'Ёлка', 'Привет'];
		for (let i = 1; i < word.length; i++) expect(compareWords(word[i - 1]!, word[i]!), `${word[i - 1]} ${word[i]}`).toBeLessThan(0);
		expect(compareWords('Paris', 'paris')).toBe(0);
		expect(compareWords('a', 'ខ្មែរ')).toBeUndefined();
	});

	it.each(['word-sort', 'word-sort-scripts'])('sorts the strings of %s like Windows', (name) => {
		const list: [string, number][] = JSON.parse(readFileSync(new URL(`fixtures/doc/${name}.json`, import.meta.url), 'utf8'));
		for (let i = 0; i < list.length; i++) for (const j of [i + 1, i + 2, (i * 7) % list.length]) {
			const [a, b] = [list[i]!, list[j] ?? list[0]!];
			expect(Math.sign(compareWords(a[0], b[0])!), `${a[0]} ${b[0]}`).toBe(Math.sign(a[1] - b[1]));
		}
	});

	it('takes attributes in many scripts', () => {
		const d = source();
		d.addSmartTag(0, 2, { namespace: PLACES, name: 'City', attributes: [{ name: 'th', value: 'กรุงเทพ' }, { name: 'hi', value: 'दिल्ली' }, { name: 'ar', value: 'القاهرة' }, { name: 'vi', value: 'Hà Nội' }] });
		expect(d.smartTags[0]!.attributes.map((a) => a.value)).toEqual(['กรุงเทพ', 'दिल्ली', 'القاهرة', 'Hà Nội']);
	});

	it('takes attributes in East Asian scripts', () => {
		const d = source();
		d.addSmartTag(0, 2, { namespace: PLACES, name: 'City', attributes: [{ name: 'ja', value: '東京' }, { name: 'ko', value: '서울' }, { name: 'kana', value: 'トーキョー' }, { name: 'zh', value: '北京' }] });
		expect(d.smartTags[0]!.attributes.map((a) => a.value)).toEqual(['東京', '서울', 'トーキョー', '北京']);
	});
});

describe('custom XML tags', () => {
	const city = { namespace: 'urn:example:doc', name: 'city' };

	it('puts text and paragraphs in tags and takes them out again', () => {
		const d = source();
		const original = texts(d);
		d.addXmlTag(11, 16, { ...city, placeholder: 'Type a city' });
		const [, second, third] = d.paragraphs;
		d.addXmlTag(second!.cpStart, third!.cpEnd, { ...city, name: 'body' });
		const inner = d.addXmlTag(d.paragraphs[2]!.cpStart, d.paragraphs[2]!.cpEnd - 2, { ...city, name: 'part' });
		const list = () => reopen(d).xmlTags.map((t) => [t.name, t.level, t.text, t.placeholder]);
		expect(list()).toEqual([['city', 'text', 'Paris', 'Type a city'], ['body', 'paragraphs', 'Second paragraph.\r<Third one.>', undefined], ['part', 'text', 'Third one.', undefined]]);
		d.compact();
		expect(list()).toHaveLength(3);
		d.xmlTags[1]!.remove();
		expect(inner.text).toBe('Third one.');
		for (const t of d.xmlTags) t.remove();
		expect(texts(d)).toEqual(original);
	});

	it('keeps bookmarks and smart tags on their text', () => {
		const d = source();
		d.addBookmark('b', 11, 16);
		d.addSmartTag(11, 16, { namespace: PLACES, name: 'City' });
		d.addXmlTag(11, 16, city);
		expect([d.bookmarks[0]!.text, d.smartTags[0]!.text, d.xmlTags[0]!.text]).toEqual(['Paris', 'Paris', 'Paris']);
	});

	it('stores attributes as Word 16 opens them', () => {
		const d = source();
		const attributes = [{ name: 'id', value: '7' }, { name: 'land', value: 'Österreich 東京' }];
		d.addXmlTag(11, 16, { ...city, attributes });
		d.addXmlTag(0, 2, { ...city, name: 'who', attributes: [{ name: 'land', value: 'x' }] });
		expect(d.xmlTags.map((t) => t.attributes)).toEqual([[{ name: 'land', value: 'x' }], attributes]);
		// One attribute and an empty placeholder; schema, attribute, count and characters with nothing after them; the placeholder; the next tag.
		const stored = [1, 0, 0, 0, 2, 0, 0, 0, ...[0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0x78, 0], 0, 0, 12, 0];
		expect(Buffer.from(pair(d.getBytes(), 137).bytes).includes(Buffer.from(stored))).toBe(true);
		d.compact();
		expect(new DocDocument(d.getBytes()).xmlTags[1]!.attributes).toEqual(attributes);
		expect(() => d.addXmlTag(26, 30, { ...city, attributes: [{ name: 'two words', value: '7' }] })).toThrow('invalid-tag');
	});

	it('refuses other ranges', () => {
		const d = source();
		d.addXmlTag(11, 16, city);
		expect(() => d.addXmlTag(5, 14, city)).toThrow('tags-overlap');
		expect(() => d.addXmlTag(5, 60, city)).toThrow('spans-paragraphs');
		expect(() => d.replaceRange(8, 14, '')).toThrow('content-control');
	});

	it('reads attributes in both layouts and keeps their bytes', () => {
		const d = source();
		d.addXmlTag(11, 16, city);
		d.addXmlTag(0, 2, { ...city, name: 'who' });
		const src = openEditSource(d.getBytes());
		const table = [...pair(d.getBytes(), 137).bytes];
		const at = 8 + 34 - 8; // the second item: cchData, then the SDTI
		for (const value of [[2, 0, 0x37, 0, 0, 0], [1, 0, 0x37, 0], [1, 0, 0x37, 0, 0, 0]]) {
			const next = [...table];
			next.splice(8 + 28, 28, ...table.slice(8 + 28, 8 + 28 + 18), 1, 0, 0, 0, 2, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, ...value, 0, 0);
			const file = new DocDocument(writeEdit(src, { tables: new Map([[137, Uint8Array.from(next)]]) }));
			expect(file.xmlTags[1]!.attributes, String(at)).toEqual([{ name: '', value: '7' }]);
			file.xmlTags[0]!.remove();
			expect(Buffer.from(pair(file.getBytes(), 137).bytes).includes(Buffer.from(value))).toBe(true);
		}
	});
});

describe('replaceRange with removeAnchors', () => {
	const rm = { removeAnchors: true } as const;

	it('deletes notes and comments with their text', () => {
		const d = source();
		d.addFootnote(16, 'A note');
		d.addEndnote(20, 'Another');
		expect(() => d.replaceRange(11, 25, '')).toThrow('note-reference');
		d.replaceRange(11, 25, 'NEW ', rm);
		expect([texts(d)[0], d.footnotes.length, d.endnotes.length]).toEqual(['We meet in NEW he river Seine today.', 0, 0]);
	});

	it('keeps a comment on text that is only partly deleted, as Word does', () => {
		const make = () => { const d = source(); d.addComment(3, 7, 'cc'); return d; };
		const part = make();
		part.replaceRange(5, 11, '', rm);
		expect([part.comments.length, texts(part)[0]!.replace('\u0005', '')]).toEqual([1, 'We me Paris near the river Seine today.']);
		const whole = make();
		whole.replaceRange(3, 11, 'NEW ', rm);
		expect([whole.comments.length, texts(whole)[0]]).toEqual([0, 'We NEW  Paris near the river Seine today.']);
	});

	it('deletes a drawing whose anchor is in the range', () => {
		const make = () => { const d = source(); d.addTextBox(5, 'boxed'); return d; };
		const inside = make();
		inside.replaceRange(3, 9, '', rm);
		expect([inside.shapes.length, texts(inside)[0]]).toEqual([0, 'We in Paris near the river Seine today.']);
		const beside = make();
		beside.replaceRange(5, 9, '', rm);
		expect(beside.shapes).toHaveLength(1);
		const across = make();
		across.replaceRange(5, across.paragraphs[1]!.cpStart, '', rm);
		expect([across.shapes.length, across.textBoxes.length, texts(across)]).toEqual([0, 0, ['We meSecond paragraph.', 'Third one.']]);
	});

	it('keeps without being asked what Word keeps', () => {
		// Results of typing over these selections in Word 16.
		const show = (d: DocDocument) => texts(d).join('|').replaceAll('\b', '^');
		const drawn = () => {
			const d = createDoc();
			d.replaceRange(0, 0, 'abcdef\rgh\rij');
			for (const cp of [10, 8, 7, 4, 4, 2]) d.addShape(cp, { type: 'rectangle', leftTwips: 200, topTwips: 200, widthTwips: 300, heightTwips: 300 });
			return d;
		};
		expect(show(drawn())).toBe('ab^cd^^ef|^g^h|^ij');
		for (const [from, to, word] of [
			[2, 4, 'ab^XYd^^ef|^g^h|^ij'], [3, 7, 'ab^XY^^ef|^g^h|^ij'], [1, 3, 'aXY^cd^^ef|^g^h|^ij'], [5, 8, 'ab^cd^^XYf|^g^h|^ij'], [6, 9, 'ab^cd^^XY|^g^h|^ij'], [8, 11, 'ab^cd^^eXY^g^h|^ij'],
		] as const) {
			const d = drawn();
			d.replaceRange(from, to, 'XY');
			expect([show(d), d.shapes.length], `${from} ${to}`).toEqual([word, 6]);
		}
		expect(() => drawn().replaceRange(1, 5, 'XY')).toThrow('drawing-anchor');
		expect(() => drawn().replaceRange(2, 3, '')).toThrow('drawing-anchor');
		const only = drawn();
		only.replaceRange(2, 3, 'XY', rm);
		expect([show(only), only.shapes.length]).toEqual(['abXYcd^^ef|^g^h|^ij', 5]);

		// Two comments that overlap: the text of the second begins in the range, so it begins after the new text.
		const d = source();
		d.addComment(11, 20, 'one');
		d.addComment(17, 38, 'two');
		const comments = () => openEditSource(d.getBytes()).structure.comments;
		const mark = comments()[0]!.refCp;
		d.replaceRange(15, mark + 3, 'XY');
		const [one, two] = comments();
		expect(texts(d)[0]!.replaceAll('\u0005', '©')).toBe('We meet in Pari©XYthe river Seine© today.');
		expect([one!.scope, two!.scope!.cpStart]).toEqual([{ cpStart: 11, cpEnd: 15 }, 18]);
	});

	it('leaves comments at the ends of the range on the side where Word leaves them', () => {
		// Results of typing over these letters in Word 16, whose user cannot select the mark of a comment (©) by itself.
		const commented = (scopes: ReadonlyArray<readonly [number, number]>) => {
			const d = createDoc();
			d.replaceRange(0, 0, 'abcdefgh');
			for (const [from, to] of [...scopes].reverse()) d.addComment(from, to, 'remark');
			return d;
		};
		const show = (d: DocDocument) => {
			const { comments } = openEditSource(d.getBytes()).structure, text = [...d.paragraphs[0]!.text.replaceAll('\u0005', '©'), ''];
			return text.map((ch, i) => `${comments.some((c) => c.scope?.cpEnd === i) ? ']' : ''}${comments.some((c) => c.scope?.cpStart === i) ? '[' : ''}${ch}`).join('');
		};
		expect(show(commented([[2, 5]]))).toBe('ab[cde]©fgh');
		for (const [scopes, letters, word] of [
			[[[2, 5]], 'c', 'abXY[de]©fgh'], [[[2, 5]], 'bc', 'aXY[de]©fgh'], [[[2, 5]], 'd', 'ab[cXYe]©fgh'], [[[2, 5]], 'e', 'ab[cd]©XYfgh'], [[[2, 5]], 'de', 'ab[c]©XYfgh'], [[[2, 5]], 'cde', 'abXYfgh'], [[[2, 5]], 'f', 'ab[cde]©XYgh'],
			[[[4, 8]], 'gh', 'abcd[ef]©XY'], [[[0, 8]], 'ab', 'XY[cdefgh]©'], [[[1, 5], [3, 6]], 'bcde', 'aXY[f]©gh'], [[[1, 5], [3, 6]], 'cde', 'a[b]©XY[f]©gh'], [[[3, 3]], 'c', 'abXY©defgh'],
		] as const) {
			const d = commented(scopes), text = d.paragraphs[0]!.text;
			d.replaceRange(text.indexOf(letters[0]!), text.indexOf(letters.at(-1)!) + 1, 'XY', rm);
			expect(show(d), `${JSON.stringify(scopes)} ${letters}`).toBe(word);
		}
	});

	it('takes whole fields, and XML tags that lie in the range', () => {
		const d = source();
		d.addField(8, 'QUOTE "x"', 'result');
		const f = d.fields[0]!.details;
		d.replaceRange(f.cpBegin + 3, f.cpEnd + 3, '', rm);
		expect([d.fields.length, texts(d)[0]]).toEqual([0, 'We meet  Paris near the river Seine today.']);
		d.addXmlTag(9, 14, { namespace: 'urn:x', name: 'city' });
		d.replaceRange(3, 12, '', rm);
		expect([d.xmlTags.length, texts(d)[0]]).toEqual([1, 'We <ris> near the river Seine today.']);
		d.replaceRange(0, 9, '', rm);
		expect([d.xmlTags.length, texts(d)[0]]).toEqual([0, 'near the river Seine today.']);
	});
});
