/**
 * The storages of a form as a tree: a form, and each frame, MultiPage and
 * page in it, has a storage with its properties and the places of its
 * controls (`f`), and the state of those controls (`o`) ([MS-OFORMS] 2.1.2).
 *
 * @module vba-form-tree
 */

import { readText } from './ppt/edit/control-font.js';
import { storedPictureSize } from './ppt/edit/control-picture.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { FormReader, malformed, readBlock, writeBlock, type FormField, type FormValues } from './vba-form-block.js';
import { VbaError } from './vba-limits.js';
import type { VbaPreservedEntry } from './vba-model.js';

/** [MS-OFORMS] 2.2.10.2. */
const FORM: readonly FormField[] = [
	['fillColor', 1, 4], ['textColor', 2, 4], ['nextId', 3, 4], ['flags', 6, 4], ['borderStyle', 7, 1], ['pointer', 8, 1], ['scrollBars', 9, 1],
	['size', 10, 'pair'], ['logicalSize', 11, 'pair'], ['scroll', 12, 'pair'], ['groups', 13, 4], ['mouseIcon', 15, 2], ['cycle', 16, 1],
	['effect', 17, 1], ['borderColor', 18, 4], ['caption', 19, 'text'], ['font', 20, 2], ['picture', 21, 2], ['zoom', 22, 4],
	['pictureAlignment', 23, 1], ['tiling', 24, 'flag'], ['pictureSizeMode', 25, 1], ['cookie', 26, 4], ['drawBuffer', 27, 4],
];
/** [MS-OFORMS] 2.2.10.12.2. */
const SITE: readonly FormField[] = [
	['name', 0, 'text'], ['tag', 1, 'text'], ['id', 2, 4], ['help', 3, 4], ['flags', 4, 4], ['size', 5, 4], ['tabIndex', 6, 2], ['class', 7, 2],
	['position', 8, 'pair'], ['group', 9, 2], ['tip', 11, 'text'], ['license', 12, 'text'], ['source', 13, 'text'], ['rows', 14, 'text'],
];
const PAGE: readonly FormField[] = [['effect', 1, 4], ['period', 2, 4]];
const PAGES: readonly FormField[] = [['count', 1, 4], ['strip', 2, 4], ['disabled', 3, 'flag']];

export const FORM_ENABLED = 4;
const FORM_HAS_DESIGN = 0x4000;
const FORM_NO_CLASSES = 0x8000;
export const SITE_DEFAULT = 0x33;
/** The control has its state in the `o` stream, and not in a storage of its own. */
const SITE_STREAMED = 0x10;
export const SITE_PROMOTES = 0x40000;
export const PAGE_CLASS = 7;
export const FRAME_CLASS = 14;
export const MULTI_PAGE_CLASS = 57;
export const TAB_STRIP_CLASS = 18;
const NO_CLASS = 0x7fff;

export const STANDARD_FONT = Uint8Array.from([0x03, 0x52, 0xe3, 0x0b, 0x91, 0x8f, 0xce, 0x11, 0x9d, 0xe3, 0x00, 0xaa, 0x00, 0x4b, 0xb8, 0x51]);
export const TEXT_FONT = Uint8Array.from([0x20, 0x09, 0xc2, 0xaf, 0x4e, 0xda, 0xce, 0x11, 0xb9, 0x43, 0x00, 0xaa, 0x00, 0x68, 0x87, 0xb4]);
const CONTAINERS: Readonly<Record<number, { clsid: string; name?: string }>> = {
	[PAGE_CLASS]: { clsid: 'f0692ac6dc16ce119e9800aa00574a4f', name: 'Forms.Form.1' },
	[FRAME_CLASS]: { clsid: '2020186e60f4ce119bcd00aa00608e01', name: 'Forms.Frame.1' },
	[MULTI_PAGE_CLASS]: { clsid: '7013e3467a3fce11bed600aa00611080', name: 'Forms.MultiPage.1' },
};

const MAX_CONTROLS = 4096;
const MAX_DEPTH = 24;

export interface FormSite {
	values: FormValues;
	depth: number;
	/** State in the `o` stream. */
	state?: Uint8Array;
	/** A frame, a MultiPage or a page. */
	parent?: FormParent;
	/** Storage of a control that is not one of Microsoft Forms, with paths below it. */
	other?: { clsid?: Uint8Array; entries: VbaPreservedEntry[] };
}
export interface FormParent {
	values: FormValues;
	/** Pictures as they are stored, and the font with its class. */
	mouseIcon?: Uint8Array;
	picture?: Uint8Array;
	font?: Uint8Array;
	/** Classes of the controls of other libraries ([MS-OFORMS] 2.2.10.10). The frames and pages of a form
	 * number them by the table of the form, and so share this list with it. */
	classes: Uint8Array[];
	sharesClasses?: true;
	/** Code page of the project, for the few texts that are not Unicode. */
	codePage?: number;
	sites: FormSite[];
	/** Settings of the design view. */
	design?: Uint8Array;
	/** Settings of the pages of a MultiPage; the first is for its tab strip. */
	pages?: { items: FormValues[]; values: FormValues; ids: number[] };
	/** Streams and storages that nothing describes. */
	extra: VbaPreservedEntry[];
}

const same = (a: string, b: string): boolean => a.toUpperCase() === b.toUpperCase();
const childName = (id: number): string => `i${String(id).padStart(2, '0')}`;
const hexBytes = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../g)!, (byte) => Number.parseInt(byte, 16));
const number = (values: FormValues, name: string, fallback: number): number => (values.get(name) as number | undefined) ?? fallback;
export const siteClass = (site: FormSite): number => number(site.values, 'class', NO_CLASS);
export const siteId = (site: FormSite): number => number(site.values, 'id', 0) | 0;

function readFont(stream: FormReader): Uint8Array {
	const start = stream.at;
	const kind = stream.take(16);
	if (kind.every((byte, i) => byte === TEXT_FONT[i])) {
		const text = readText(stream.bytes.subarray(stream.at));
		stream.take(text?.size ?? malformed('a damaged font'));
	} else if (kind.every((byte, i) => byte === STANDARD_FONT[i])) {
		if (stream.number(1) !== 1) malformed('a font of an unknown version');
		stream.take(9);
		stream.take(stream.number(1));
	} else malformed('a font of an unknown kind');
	return stream.bytes.slice(start, stream.at);
}
function readPicture(stream: FormReader): Uint8Array {
	return stream.take(storedPictureSize(stream.bytes, stream.at) ?? malformed('a damaged picture')).slice();
}

/** Read the storage at `path` of the entries of a project. */
export function readFormTree(entries: readonly VbaPreservedEntry[], path: readonly string[], budget = { controls: MAX_CONTROLS }, cls = PAGE_CLASS, outer?: Uint8Array[]): FormParent {
	if (path.length > MAX_DEPTH) malformed('too many nested frames');
	const inside = entries.filter((item) => item.path.length > path.length && path.every((name, i) => same(name, item.path[i]!)));
	const stream = (name: string): Uint8Array | undefined => inside.find((item) => item.data && item.path.length === path.length + 1 && same(item.path[path.length]!, name))?.data;
	const used = new Set(['F', 'O', '\u0001COMPOBJ']);
	const f = new FormReader(stream('f') ?? malformed('no property stream'));
	const o = new FormReader(stream('o') ?? new Uint8Array(0));
	const values = readBlock(f, FORM, 0x0400);
	const flags = number(values, 'flags', FORM_ENABLED);
	const result: FormParent = { values, classes: outer ?? [], ...(outer ? { sharesClasses: true as const } : {}), sites: [], extra: [] };
	if (values.has('mouseIcon')) result.mouseIcon = readPicture(f);
	if (values.has('font')) result.font = readFont(f);
	if (values.has('picture')) result.picture = readPicture(f);
	if (!(flags & FORM_NO_CLASSES)) {
		const count = f.number(2);
		if (count) {
			result.classes = Array.from({ length: count }, () => {
				const start = f.at;
				f.take(2);
				f.take(f.number(2));
				return f.bytes.slice(start, f.at);
			});
			delete result.sharesClasses;
		}
	}
	const count = f.number(4);
	if ((budget.controls -= count) < 0) throw new VbaError('limit-exceeded', `A form can have at most ${MAX_CONTROLS} controls`);
	const sites = new FormReader(f.take(f.number(4)));
	const depths: number[] = [];
	while (depths.length < count) {
		const depth = sites.number(1);
		const type = sites.number(1);
		const repeat = type & 0x80 ? type & 0x7f : 1;
		if ((type & 0x80 ? sites.number(1) : type) !== 1 || !repeat || repeat > count - depths.length) malformed('a control of an unknown kind');
		for (let i = 0; i < repeat; i++) depths.push(depth);
	}
	sites.align(4);
	for (const depth of depths) {
		const site: FormSite = { values: readBlock(sites, SITE, 0), depth };
		if (number(site.values, 'flags', SITE_DEFAULT) & SITE_STREAMED) site.state = o.take(number(site.values, 'size', 0)).slice();
		else {
			const name = childName(siteId(site));
			const child = inside.find((item) => !item.data && item.path.length === path.length + 1 && same(item.path[path.length]!, name)) ?? malformed('a control without its storage');
			if (used.has(name.toUpperCase())) malformed('two controls with one storage');
			used.add(name.toUpperCase());
			if (CONTAINERS[siteClass(site)]) site.parent = readFormTree(inside, child.path, budget, siteClass(site), result.classes);
			else
				site.other = {
					...(child.clsid ? { clsid: child.clsid } : {}),
					entries: inside.filter((item) => item.path.length > path.length + 1 && same(item.path[path.length]!, name)).map((item) => ({ ...item, path: item.path.slice(path.length + 1) })),
				};
		}
		result.sites.push(site);
	}
	if (sites.left || o.left) malformed('bytes that belong to no control');
	if (flags & FORM_HAS_DESIGN) {
		const start = f.at;
		f.take(2);
		f.take(f.number(2));
		result.design = f.bytes.slice(start, f.at);
	}
	if (f.left) malformed('bytes that belong to no control');
	if (cls === MULTI_PAGE_CLASS) {
		used.add('X');
		result.pages = readPages(new FormReader(stream('x') ?? malformed('no settings of its pages')), result.sites);
	}
	result.extra = inside.filter((item) => !used.has(item.path[path.length]!.toUpperCase())).map((item) => ({ ...item, path: item.path.slice(path.length) }));
	return result;
}

function readPages(x: FormReader, sites: readonly FormSite[]): NonNullable<FormParent['pages']> {
	const count = sites.filter(({ parent }) => parent).length;
	const items = Array.from({ length: count + 1 }, () => readBlock(x, PAGE));
	const values = readBlock(x, PAGES);
	const ids = Array.from({ length: count }, () => x.number(4) | 0);
	const pages = new Set(sites.filter((site) => siteClass(site) === PAGE_CLASS).map(siteId));
	if (x.left || number(values, 'count', -1) !== count || new Set(ids).size !== count || !ids.every((id) => pages.has(id))) malformed('damaged settings of its pages');
	const strip = sites.find((site) => siteId(site) === number(values, 'strip', 0));
	if (!strip?.state || siteClass(strip) !== TAB_STRIP_CLASS) malformed('a MultiPage without tabs');
	return { items, values, ids };
}

/** [MS-OLEDS] 2.3.8, as Microsoft Forms writes it. */
function compObj(cls?: number): Uint8Array {
	const w = new ByteWriter().u32(0xfffe0001).u32(0x00000a03).u32(0xffffffff);
	const text = (value: string): void => void w.u32(value.length + 1).bytes(Uint8Array.from(`${value}\0`, (char) => char.charCodeAt(0)));
	const container = cls === undefined ? undefined : CONTAINERS[cls]!;
	w.bytes(container ? hexBytes(container.clsid) : new Uint8Array(16));
	text(`Microsoft Forms 2.0 ${cls === FRAME_CLASS ? 'Frame' : 'Form'}`);
	text('Embedded Object');
	if (container?.name) text(container.name);
	else w.u32(0);
	return w.u32(0x71b239f4).u32(0).u32(0).u32(0).toBytes();
}

/** The entries of the storage at `path`, without the storage itself. */
export function writeFormTree(tree: FormParent, path: readonly string[], cls?: number): VbaPreservedEntry[] {
	const { values, sites, pages } = tree;
	for (const name of ['mouseIcon', 'font', 'picture'] as const)
		if (tree[name]) values.set(name, 0xffff);
		else values.delete(name);
	const o = new ByteWriter();
	const places = new ByteWriter();
	const children: VbaPreservedEntry[] = [];
	const kinds = new ByteWriter();
	for (let i = 0; i < sites.length; ) {
		const { depth } = sites[i]!;
		let repeat = 1;
		while (repeat < 0x7f && sites[i + repeat]?.depth === depth) repeat++;
		kinds.u8(depth);
		if (repeat > 1) kinds.u8(0x80 | repeat);
		kinds.u8(1);
		i += repeat;
	}
	while (kinds.size % 4) kinds.u8(0);
	for (const site of sites) {
		if (site.state) {
			site.values.set('size', site.state.length);
			o.bytes(site.state);
		} else {
			const child = [...path, childName(siteId(site))];
			const kind = site.parent && siteClass(site);
			const clsid = kind === undefined ? site.other!.clsid : hexBytes(CONTAINERS[kind]!.clsid);
			children.push({ path: child, ...(clsid ? { clsid } : {}) });
			if (site.parent) children.push(...writeFormTree(site.parent, child, kind));
			else children.push(...site.other!.entries.map((item) => ({ ...item, path: [...child, ...item.path] })));
		}
		places.bytes(writeBlock(site.values, SITE, 0));
	}
	const f = new ByteWriter().bytes(writeBlock(values, FORM, 0x0400));
	for (const part of [tree.mouseIcon, tree.font, tree.picture]) if (part) f.bytes(part);
	const flags = number(values, 'flags', FORM_ENABLED);
	if (!(flags & FORM_NO_CLASSES)) {
		const classes = tree.sharesClasses ? [] : tree.classes;
		f.u16(classes.length);
		for (const item of classes) f.bytes(item);
	}
	f.u32(sites.length).u32(sites.length ? kinds.size + places.size : 0).bytes(kinds.toBytes()).bytes(places.toBytes());
	if (flags & FORM_HAS_DESIGN) f.bytes(tree.design!);
	const stream = (name: string, data: Uint8Array): VbaPreservedEntry => ({ path: [...path, name], data });
	const result = [stream('f', f.toBytes()), stream('o', o.toBytes()), stream('\u0001CompObj', compObj(cls))];
	if (pages) {
		const x = new ByteWriter();
		for (const item of pages.items) x.bytes(writeBlock(item, PAGE));
		x.bytes(writeBlock(pages.values, PAGES));
		for (const id of pages.ids) x.i32(id);
		result.push(stream('x', x.toBytes()));
	}
	return [...result, ...children, ...tree.extra.map((item) => ({ ...item, path: [...path, ...item.path] }))];
}
