/**
 * Add and remove smart tags and custom XML tags. The text they enclose stays.
 *
 * @module doc-edit-tags
 */
import { refuse } from './doc-edit-error.js';
import { neighbourFormatting, storyAt, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeSplices } from './doc-edit-parts.js';
import type { Splice } from './doc-edit-parts.js';
import { u32 } from './doc-edit-pictures.js';
import { concatBytes, prl } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { readSmartTags, readXmlTags, TAG_TABLES } from './doc-tags.js';
import { unlistedFields } from './doc-unlisted-fields.js';
import { compareWords } from './doc-word-sort.js';
import type { DocTagAttribute, Schema, SmartStore, TagKind } from './doc-tags.js';

export interface DocNewTag {
	/** URI of the vocabulary, such as `urn:example:places`. */
	readonly namespace: string;
	readonly name: string;
	readonly attributes?: readonly DocTagAttribute[];
}

export interface DocNewXmlTag extends DocNewTag {
	/** Text Word 2003 shows while the tag is empty. */
	readonly placeholder?: string;
}

/** The Dop, and the byte of its Dop2002 with fEmbedFactoids. */
const [PROPERTIES, EMBED_TAGS] = [31, 548];
const MAX_TEXT = 0x7fff;
const SPECIAL = prl(0x0855, 1);

const u16 = (v: number): number[] => [v & 255, v >>> 8];
const bytes = (...values: number[]): Uint8Array => Uint8Array.from(values);
const utf16 = (text: string): Uint8Array => bytes(...Array.from({ length: text.length }, (_, i) => u16(text.charCodeAt(i))).flat());
const packed = (text: string): Uint8Array => (/^[\0-\xff]*$/u.test(text)
	? concatBytes([bytes(...u16(text.length | 0x8000)), Uint8Array.from(text, (c) => c.charCodeAt(0))]) : concatBytes([bytes(...u16(text.length)), utf16(text)]));

function plain(value: unknown, empty = false): string {
	if (typeof value !== 'string' || (!empty && value === '') || value.length > MAX_TEXT || /[\0-\u0008\u000b\u000c\u000e-\u001f]/u.test(value)) return refuse('invalid-tag');
	return value;
}

function checked(tag: DocNewTag): { namespace: string; name: string; attributes: DocTagAttribute[] } {
	const name = (value: unknown) => (/^[\p{L}_][\p{L}\p{M}\p{N}_.\-]*$/u.test(plain(value)) ? value as string : refuse('invalid-tag'));
	// Word leaves out attributes without a value.
	const attributes = (tag.attributes ?? []).map((a) => ({ name: name(a.name), value: plain(a.value) }));
	if (attributes.length > 1024 || new Set(attributes.map((a) => a.name)).size !== attributes.length) refuse('invalid-tag');
	return { namespace: plain(tag.namespace), name: name(tag.name), attributes };
}

interface Range { start: number; end: number }

/** The two position tables. Starts are sorted; the limits link back to them. */
function positions(src: EditSource, kind: TagKind, items: readonly (Range & { bkc?: number })[]): Map<number, Uint8Array | null> {
	const t = TAG_TABLES[kind];
	const last = src.ctx.plc(t.starts, t.startSize)?.cps.at(-1) ?? Object.values(src.ctx.extents).reduce((n, e) => n + e.length, 0) + 2;
	const limits = items.map((x, i) => ({ x, i })).sort((a, b) => a.x.end - b.x.end || b.x.start - a.x.start || b.i - a.i);
	const place = new Map(limits.map(({ i }, k) => [i, k]));
	const around = (cp: number) => items.filter((x) => x.start <= cp && cp < x.end).length;
	const wide = kind === 'xml';
	const cps = (list: readonly number[]) => bytes(...[...list, last].flatMap(u32));
	return new Map([
		[t.starts, concatBytes([cps(items.map((x) => x.start)), ...items.map((x, i) => (wide
			? bytes(...u32(place.get(i)!), ...u16(x.bkc ?? 0), ...u32(around(x.start))) : bytes(...u16(place.get(i)!), 0, 0, ...u16(around(x.start)))))])],
		[t.limits, concatBytes([cps(limits.map(({ x }) => x.end)), ...limits.map(({ x, i }) => (wide
			? bytes(...u32(i), ...u32(around(x.end))) : bytes(...u16(i), ...u16(around(x.end)))))])],
	]);
}

function save(src: EditSource, tables: Map<number, Uint8Array | null>): EditOutcome {
	// Files of Word 97 and 2000 have no room for these tables.
	for (const index of tables.keys()) if (index >= src.ctx.fib.fibRgFcLcbCount) refuse('file-version');
	return { bytes: writeEdit(src, { tables }), text: src.ctx.text, moves: [] };
}

/** Document properties that say the file has smart tags; without them Word leaves the tags out. */
function embedding({ ctx }: EditSource): Uint8Array {
	const { fc, lcb } = ctx.pair(PROPERTIES);
	if (lcb <= EMBED_TAGS || fc > ctx.table.length - lcb) return refuse('file-version');
	const out = ctx.table.slice(fc, fc + lcb);
	out[EMBED_TAGS]! |= 8;
	return out;
}

function saveSmart(src: EditSource, items: ReturnType<typeof readSmartTags>['items'], { types, strings }: SmartStore): EditOutcome {
	if (!items.length) return save(src, new Map([[114, null], [115, null], [117, null], [118, null]]));
	const type = (t: SmartStore['types'][number]) => {
		const body = concatBytes([bytes(...u32(t.id)), packed(t.uri), packed(t.tag), packed(t.url)]);
		return concatBytes([bytes(...u32(body.length)), body]);
	};
	const tables = positions(src, 'smart', items);
	tables.set(PROPERTIES, embedding(src));
	tables.set(114, concatBytes([bytes(0xff, 0xff, ...u16(items.length), 0, 0), ...items.map((x) => concatBytes([bytes(6, 0), x.info]))]));
	tables.set(118, concatBytes([
		bytes(...u32(types.length)), ...types.map(type), bytes(12, 0, 0, 1, 0, 0, 0, 0, ...u32(strings.length)), ...strings.map(packed),
		...items.map((x) => concatBytes([bytes(...u16(x.type), ...u16(x.properties.length), ...u16(x.unknown.length), ...x.properties.flat().flatMap(u32)), x.unknown])),
	]));
	return save(src, tables);
}

/**
 * The strings of all tags with new ones, in Word's order, and the new places of the old ones. Word drops every
 * smart tag of a file whose strings are out of order or differ only in case.
 */
function mergeStrings(old: readonly string[], added: readonly string[]): { strings: string[]; places: number[] } {
	const strings = [...old];
	for (const text of added) {
		if (strings.includes(text)) continue;
		let at = 0;
		for (; at < strings.length; at++) {
			const order = compareWords(text, strings[at]!) ?? refuse('unsupported-tag-text');
			if (order === 0) refuse('tag-text-case');
			if (order < 0) break;
		}
		if (compareWords(text, text) === undefined) refuse('unsupported-tag-text');
		strings.splice(at, 0, text);
	}
	return { strings, places: old.map((text) => strings.indexOf(text)) };
}

/** Put `[start, end)` of one story in a smart tag. */
export function addSmartTag(src: EditSource, start: number, end: number, tag: DocNewTag): EditOutcome {
	const { namespace, name, attributes } = checked(tag);
	storyAt(src, start, end);
	if (end <= start) refuse('invalid-range');
	const { items, store } = readSmartTags(src.ctx);
	if (items.some((x) => (x.start < start && x.end > start && x.end < end) || (x.start > start && x.start < end && x.end > end))) refuse('tags-overlap');
	if (items.length >= 0x3ffb) refuse('resource-limit');
	const { strings, places } = mergeStrings(store.strings, attributes.flatMap((a) => [a.name, a.value]));
	for (const x of items) x.properties = x.properties.map(([k, v]) => [places[k]!, places[v]!]);
	let type = store.types.find((t) => t.uri === namespace && t.tag === name)?.id;
	if (type === undefined) {
		type = Math.max(0, ...store.types.map((t) => t.id)) + 1;
		if (type > 0xffff) refuse('resource-limit');
		store.types.push({ id: type, uri: namespace, tag: name, url: '' });
	}
	const ids = new DataView(new ArrayBuffer(4));
	ids.setUint32(0, Math.max(0, ...items.map((x) => new DataView(x.info.buffer).getUint32(0, true))) + 1 || 1, true);
	const info = concatBytes([new Uint8Array(ids.buffer), new Uint8Array(8)]);
	// Word lists an inner tag before an outer one that starts at the same place.
	const at = items.findIndex((x) => x.start > start || (x.start === start && x.end > end));
	items.splice(at < 0 ? items.length : at, 0, { start, end, info, type, properties: attributes.map((a) => [strings.indexOf(a.name), strings.indexOf(a.value)]), unknown: new Uint8Array(0) });
	return saveSmart(src, items, { types: store.types, strings });
}

/** Remove a smart tag by its place in the list. */
export function removeSmartTag(src: EditSource, index: number): EditOutcome {
	const { items, store } = readSmartTags(src.ctx);
	if (!items[index]) refuse('stale-tag');
	items.splice(index, 1);
	return saveSmart(src, items, store);
}

function saveXml(src: EditSource, items: ReturnType<typeof readXmlTags>['items'], schemas: readonly Schema[]): Map<number, Uint8Array | null> {
	if (!items.length) return new Map([[137, null], [138, null], [139, null]]);
	const tables = positions(src, 'xml', items);
	const terminated = (text: string) => concatBytes([utf16(text), bytes(0, 0)]);
	tables.set(137, concatBytes([bytes(0xff, 0xff, ...u32(items.length), 0, 0), ...items.map((x) => {
		const placeholder = terminated(x.placeholder);
		return concatBytes([
			bytes(12, 0, ...[x.id, x.schema, x.element, x.level, x.attributes.length, placeholder.length].flatMap(u32)),
			x.raw, placeholder,
		]);
	})]));
	const table = (list: readonly string[]) => concatBytes([bytes(0xff, 0xff, ...u32(list.length), 0, 0), ...list.flatMap((t) => [bytes(...u16(t.length)), utf16(t)])]);
	tables.set(136, concatBytes([bytes(...u32(schemas.length)), ...schemas.flatMap((s) => [bytes(...u16(s.uri.length)), utf16(s.uri), bytes(...u16(s.manifest.length)), utf16(s.manifest), table(s.elements), table(s.attributes)])]));
	return tables;
}

/**
 * Put text of one paragraph, or whole paragraphs, in a custom XML tag. `[start, end)` must not cut through
 * another tag. For whole paragraphs `end` is that of the last one or the place of its mark.
 */
export function addXmlTag(src: EditSource, start: number, end: number, tag: DocNewXmlTag): EditOutcome {
	const { namespace, name, attributes } = checked(tag);
	const placeholder = plain(tag.placeholder ?? '', true);
	storyAt(src, start, end);
	const first = paragraphAt(src, start), last = paragraphAt(src, Math.max(start, end - 1));
	const whole = start === first.cpStart && (end === last.cpEnd || (end === last.cpEnd - 1 && first !== last));
	if (!whole && first !== last) refuse('spans-paragraphs');
	if (first !== last && (tableRole(first) !== 'none' || tableRole(last) !== 'none')) refuse('table-boundary');
	if (tableRole(first) === 'row' || (src.ctx.text[last.cpEnd - 1] === '\u000c' && end === last.cpEnd)) refuse('invalid-range');
	// Marks of paragraphs stay outside: Word shows the tags within the first and the last paragraph.
	const close = whole ? last.cpEnd - 1 : end;
	if (src.guards.has(start)) refuse('closing-paragraph');
	for (const f of [...src.fields, ...unlistedFields(src)]) {
		const inside = [f.cpBegin, f.cpSeparator ?? f.cpEnd, f.cpEnd].filter((cp) => cp >= start && cp < close).length;
		if (inside === 1 || inside === 2) refuse('field-structure');
	}
	const { items } = readXmlTags(src.ctx);
	if (items.some((x) => (x.start < start && x.end > start && x.end <= close) || (x.start >= start && x.start < close && x.end > close))) refuse('tags-overlap');
	const mark = (at: number, ch: string): Splice => {
		const p = paragraphAt(src, at);
		const look = neighbourFormatting(readBlock(src, p.cpStart, p.cpEnd), at - p.cpStart, at - p.cpStart);
		// Tags and bookmarks that start here stay inside the opening mark and outside the closing one.
		return { start: at, end: at, text: ch, before: true, runs: [{ length: 1, grpprl: concatBytes([look, SPECIAL]) }] };
	};
	const opening = mark(start, '<'), closing = mark(close, '>');
	const splices = start === close ? [{ ...opening, text: '<>', runs: [{ length: 2, grpprl: opening.runs[0]!.grpprl }] }] : [opening, closing];
	return chain(src, [(s) => writeSplices(s, splices), (s) => {
		const { items: own, schemas } = readXmlTags(s.ctx);
		let schema = schemas.findIndex((x) => x.uri === namespace);
		if (schema < 0) schema = schemas.push({ uri: namespace, manifest: '', elements: [], attributes: [] }) - 1;
		const index = (list: string[], value: string) => (list.includes(value) ? list.indexOf(value) : list.push(value) - 1);
		const list = attributes.map((a) => ({ schema, index: index(schemas[schema]!.attributes, a.name), value: a.value }));
		const at = own.findIndex((x) => x.start > start);
		own.splice(at < 0 ? own.length : at, 0, {
			start, end: close + 2, id: Math.max(0, ...own.map((x) => x.id)) + 1, schema, element: index(schemas[schema]!.elements, name), level: whole ? 2 : 1, bkc: 0, placeholder,
			attributes: list,
			// Word 16 opens the file only when nothing follows the counted value, unlike what [MS-DOC] FSDAP says.
			raw: concatBytes(list.map((a) => concatBytes([bytes(...u32(a.schema), ...u32(a.index), ...u16(a.value.length)), utf16(a.value)]))),
		});
		return save(s, saveXml(s, own, schemas));
	}]);
}

/** Remove a custom XML tag and its two marks by its place in the list. */
export function removeXmlTag(src: EditSource, index: number): EditOutcome {
	const { items, schemas } = readXmlTags(src.ctx);
	const own = items[index] ?? refuse('stale-tag');
	items.splice(index, 1);
	const cut = (start: number): Splice => ({ start, end: start + 1, text: '', runs: [] });
	if (src.ctx.text[own.start] !== '<' || src.ctx.text[own.end - 1] !== '>') refuse('invalid-table-138');
	return chain(src, [(s) => save(s, saveXml(s, items, schemas)), (s) => writeSplices(s, own.end - own.start === 2 ? [{ start: own.start, end: own.end, text: '', runs: [] }] : [cut(own.start), cut(own.end - 1)])]);
}
