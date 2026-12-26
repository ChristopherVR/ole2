/**
 * Smart tags and the custom XML tags of Word 2003.
 *
 * Both are bookmarks with more data: a table of starts,
 * one of limits and one with the details. Names and attributes of smart tags are
 * in a property bag store ([MS-OSHARED] 2.3.4), those of XML tags in the list of
 * schemas (Hplxsdr). XML tags also have a special character at either end.
 *
 * @module doc-tags
 */
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import type { DocStoryId, StoryContext } from './doc-story.js';

export interface DocTagAttribute {
	readonly name: string;
	readonly value: string;
}

/** What a tag says about its text. */
export interface DocTag {
	readonly namespace: string;
	readonly name: string;
	readonly attributes: readonly DocTagAttribute[];
	readonly story: DocStoryId;
	/** Absolute CPs of the range; that of an XML tag includes its two marks. */
	readonly cpStart: number;
	readonly cpEnd: number;
	/** What an XML tag encloses. */
	readonly level?: 'text' | 'paragraphs' | 'cells' | 'rows';
	/** Text Word 2003 shows while an XML tag is empty. */
	readonly placeholder?: string;
}

export const TAG_TABLES = {
	smart: { details: 114, starts: 115, limits: 117, store: 118, startSize: 6, limitSize: 4 },
	xml: { details: 137, starts: 138, limits: 139, store: 136, startSize: 10, limitSize: 8 },
} as const;
export type TagKind = keyof typeof TAG_TABLES;

export interface SmartType { id: number; uri: string; tag: string; url: string }
export interface SmartStore { types: SmartType[]; strings: string[] }
export interface SmartItem {
	start: number;
	end: number;
	/** FACTOIDINFO. */
	info: Uint8Array;
	type: number;
	/** Indexes of names and values in the string table. */
	properties: [number, number][];
	unknown: Uint8Array;
}

export interface Schema { uri: string; manifest: string; elements: string[]; attributes: string[] }
export interface XmlItem {
	start: number;
	end: number;
	id: number;
	schema: number;
	element: number;
	level: number;
	attributes: { schema: number; index: number; value: string }[];
	/** The attributes as the file has them. */
	raw: Uint8Array;
	placeholder: string;
	/** BKC of the start record. */
	bkc: number;
}

/** Reads a table and refuses to go past its end. */
class Reader {
	readonly #view: DataView;
	at = 0;
	constructor(readonly bytes: Uint8Array, readonly index: number) { this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
	#take(n: number): number {
		if (n < 0 || n > this.bytes.length - this.at) refuse(`invalid-table-${this.index}`);
		const { at } = this;
		this.at += n;
		return at;
	}
	u16(): number { return this.#view.getUint16(this.#take(2), true); }
	u32(): number { return this.#view.getUint32(this.#take(4), true); }
	raw(n: number): Uint8Array { const at = this.#take(n); return this.bytes.slice(at, at + n); }
	utf16(length: number): string {
		const at = this.#take(length * 2);
		let out = '';
		for (let i = 0; i < length; i++) out += String.fromCharCode(this.#view.getUint16(at + i * 2, true));
		return out;
	}
	/** PBString: the count, a flag for one byte per character, and the characters. */
	packed(): string {
		const head = this.u16(), length = head & 0x7fff;
		return head & 0x8000 ? String.fromCharCode(...this.raw(length)) : this.utf16(length);
	}
	/** A count that the rest of the table can hold. */
	count(value: number, size: number): number {
		return value * size > this.bytes.length - this.at ? refuse(`invalid-table-${this.index}`) : value;
	}
	get left(): number { return this.bytes.length - this.at; }
}

function open(ctx: StoryContext, index: number): Reader | undefined {
	const { fc, lcb } = ctx.pair(index);
	if (lcb === 0) return undefined;
	if (fc > ctx.table.length || lcb > ctx.table.length - fc) return refuse(`invalid-table-${index}`);
	return new Reader(ctx.table.subarray(fc, fc + lcb), index);
}

/** Start and limit of each tag, in the order of the start table. */
function ranges(ctx: StoryContext, kind: TagKind): { start: number; end: number; data: Uint8Array }[] {
	const t = TAG_TABLES[kind];
	const starts = ctx.plc(t.starts, t.startSize), limits = ctx.plc(t.limits, t.limitSize);
	if (!starts && !limits) return [];
	if (!starts || !limits || starts.count !== limits.count) return refuse(`invalid-table-${t.starts}`);
	return Array.from({ length: starts.count }, (_, i) => {
		const at = starts.dataAt(i), data = ctx.table.slice(at, at + t.startSize);
		const link = kind === 'xml' ? new DataView(data.buffer).getUint32(0, true) : data[0]! | (data[1]! << 8);
		const start = starts.cps[i]!, end = limits.cps[link] ?? -1;
		if (link >= limits.count || start < 0 || end < start || end > ctx.text.length) refuse(`invalid-table-${t.starts}`);
		return { start, end, data };
	});
}

/** Smart tags with their types and strings. Throws a refusal when the tables are damaged. */
export function readSmartTags(ctx: StoryContext): { items: SmartItem[]; store: SmartStore } {
	const store: SmartStore = { types: [], strings: [] };
	const places = ranges(ctx, 'smart');
	const details = open(ctx, 114), bags = open(ctx, 118);
	if (!places.length) return { items: [], store };
	if (!details || !bags) return refuse('invalid-table-114');
	if (details.u16() !== 0xffff || details.u16() !== places.length || details.u16() !== 0) return refuse('invalid-table-114');
	const types = bags.count(bags.u32(), 14);
	for (let i = 0; i < types; i++) {
		const size = bags.u32(), from = bags.at;
		store.types.push({ id: bags.u32(), uri: bags.packed(), tag: bags.packed(), url: bags.packed() });
		if (bags.at - from !== size) refuse('invalid-table-118');
	}
	if (bags.u16() !== 12) refuse('invalid-table-118');
	bags.u16();
	bags.u32();
	const strings = bags.count(bags.u32(), 2);
	for (let i = 0; i < strings; i++) store.strings.push(bags.packed());
	const items = places.map(({ start, end }): SmartItem => {
		if (details.u16() !== 6) refuse('invalid-table-114');
		const info = details.raw(12);
		const type = bags.u16(), count = bags.u16(), unknown = bags.u16();
		bags.count(count, 8);
		const properties = Array.from({ length: count }, (): [number, number] => [bags.u32(), bags.u32()]);
		if (!store.types.some((t) => t.id === type) || properties.some((p) => p.some((x) => x >= strings))) refuse('invalid-table-118');
		return { start, end, info, type, properties, unknown: bags.raw(unknown) };
	});
	if (bags.left) refuse('invalid-table-118');
	return { items, store };
}

function names(r: Reader): string[] {
	if (r.u16() !== 0xffff) refuse('invalid-table-136');
	const count = r.count(r.u32(), 2), extra = r.u16();
	return Array.from({ length: count }, () => {
		const text = r.utf16(r.u16());
		r.raw(extra);
		return text;
	});
}

/**
 * Custom XML tags with the schemas they use. [MS-DOC] TIQ has the two string tables of a schema the
 * wrong way round: elements name the tags and attributes their attributes.
 */
export function readXmlTags(ctx: StoryContext): { items: XmlItem[]; schemas: Schema[] } {
	const list = open(ctx, 136);
	const schemas: Schema[] = [];
	const count = list ? list.count(list.u32(), 20) : 0;
	for (let i = 0; i < count; i++) schemas.push({ uri: list!.utf16(list!.u16()), manifest: list!.utf16(list!.u16()), elements: names(list!), attributes: names(list!) });
	const places = ranges(ctx, 'xml');
	if (!places.length) return { items: [], schemas };
	const details = open(ctx, 137) ?? refuse('invalid-table-137');
	if (details.u16() !== 0xffff || details.u32() !== places.length || details.u16() !== 0) refuse('invalid-table-137');
	// [MS-DOC] FSDAP puts a zero after the counted value of an attribute. Word 16 refuses such a file and
	// takes the count for all there is, so the layout is the one that fits the table.
	const from = details.at;
	try {
		return { items: xmlItems(details, places, false), schemas };
	} catch (error) {
		if (!(error instanceof DocEditRefusal)) throw error;
		details.at = from;
		return { items: xmlItems(details, places, true), schemas };
	}
}

function xmlItems(details: Reader, places: ReturnType<typeof ranges>, terminated: boolean): XmlItem[] {
	const items = places.map(({ start, end, data }): XmlItem => {
		if (details.u16() !== 12) refuse('invalid-table-137');
		const id = details.u32(), schema = details.u32(), element = details.u32(), level = details.u32();
		const attributes = details.count(details.u32(), 10), placeholder = details.u32();
		if (level > 4 || id === 0) refuse('invalid-table-137');
		const first = details.at;
		const item: XmlItem = {
			start, end, id, schema, element, level, bkc: data[4]! | (data[5]! << 8), placeholder: '', raw: new Uint8Array(0),
			attributes: Array.from({ length: attributes }, () => {
				const [s, index] = [details.u32(), details.u32()];
				const value = details.utf16(details.u16()).replace(/\0$/u, '');
				if (terminated && details.u16() !== 0) refuse('invalid-table-137');
				return { schema: s, index, value };
			}),
		};
		item.raw = details.bytes.slice(first, details.at);
		if (placeholder & 1) refuse('invalid-table-137');
		item.placeholder = details.utf16(placeholder / 2).replace(/\0$/u, '');
		return item;
	});
	return details.left ? refuse('invalid-table-137') : items;
}

const LEVELS = [undefined, 'text', 'paragraphs', 'cells', 'rows'] as const;

/** The tags of a document in text order. */
export function readTags(ctx: StoryContext, kind: TagKind): DocTag[] {
	if (kind === 'smart') {
		const { items, store } = readSmartTags(ctx);
		return items.map((x) => {
			const type = store.types.find((t) => t.id === x.type)!;
			return {
				namespace: type.uri, name: type.tag, story: ctx.storyOf(x.start), cpStart: x.start, cpEnd: x.end,
				attributes: x.properties.map(([key, value]) => ({ name: store.strings[key]!, value: store.strings[value]! })),
			};
		});
	}
	const { items, schemas } = readXmlTags(ctx);
	return items.map((x) => {
		const level = LEVELS[x.level];
		return {
			namespace: schemas[x.schema]?.uri ?? '', name: schemas[x.schema]?.elements[x.element] ?? '',
			story: ctx.storyOf(x.start), cpStart: x.start, cpEnd: x.end,
			attributes: x.attributes.map((a) => ({ name: schemas[a.schema]?.attributes[a.index] ?? '', value: a.value })),
			...(level && { level }), ...(x.placeholder && { placeholder: x.placeholder }),
		};
	});
}

/** What tells the tags of a document apart, in the order of {@link readTags}. */
export function tagIds(ctx: StoryContext, kind: TagKind): number[] {
	return kind === 'xml' ? readXmlTags(ctx).items.map((x) => x.id)
		: readSmartTags(ctx).items.map((x) => new DataView(x.info.buffer, x.info.byteOffset).getUint32(0, true));
}
