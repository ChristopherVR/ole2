/**
 * The streams of an empty publication: one master page, one page and the
 * objects that Publisher expects beside them.
 *
 * @module pub/create
 */

import { atom, container } from '../ppt/edit/record-node.js';
import { createOlePropertySetStream } from '../ole-property-sets.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from '../ole-property-types.js';
import { buildCompoundFile } from '../ole2-tree-write.js';
import { encodeContents, PO, withChildren, type PubObject } from './contents.js';
import { DOC, PAGE, PAGE_ROLE } from './session.js';
import { entryOf } from './edit-shapes.js';
import { LANDSCAPE, MIDDLES, SIDE } from './edit-pages.js';
import { ART, BACKGROUND_DRAWING, clientRecord, encodeEscher, PAGE_DRAWING, type ArtNode } from './escher.js';
import { encodeBlock, FT, joinBytes, longField, QUILL, structField, textField, trueField, u16, u32, viewOf, withField, wordField, type PubField } from './fields.js';
import { encodeQuill, type PubQuill, type QuillChunk } from './quill.js';
import { refusePub } from './refusal.js';
import { CP, PP, writeList, writeStoredStyles, type StoredStyle } from './text-format.js';

const EMU = 12700;
const FIRST = 256;
/** Version of the file format: Publisher 2002 and later. */
const VERSION = 0x3e8001a;
const BUILD = 0x5091;
/** Version number Publisher gives its client records. */
const CLIENT_STAMP = 26;

/**
 * What each object type promises to older versions: the type from which on the
 * entry holds, marks, a level, and the oldest version that knows the type.
 */
type TypeRule = readonly [from: number, marks?: string, level?: number, order?: number, since?: number];
const LAST_TYPE = 0x8f;
const TYPE_RULES: readonly TypeRule[] = [
	[0x01, '68', 1, 1], [0x10, '8', 1, 2], [0x20, '8', 0, 3], [0x21, '8', 4, 3], [0x22, '8', 0, 3], [0x30, '678', 1, 4], [0x40, '8b', 1, 5], [0x41],
	[0x43, '678', 1, 5], [0x45, '8', 1, 5], [0x46, '8', 3, 5], [0x47, '', 0, 5], [0x48, 'b', 0, 5], [0x49, '8', 4, 5], [0x4a, '8', 3, 5], [0x4c, '8', 1, 5],
	[0x4d, '8', 4, 5], [0x4e, '8', 1, 5], [0x4f, '8', 2, 5], [0x50], [0x53, '68a', 2, 5], [0x54, '8', 0, 5], [0x55, '', 4, 5], [0x56, '8', 3, 5],
	[0x57, '8', 4, 5], [0x58, '8', 0, 5], [0x59, '678', 1, 5], [0x5a, '68b', 3, -1], [0x5b, '8', 0, 5], [0x5c, '8', 1, 5], [0x5d, '8', 3, 5], [0x5f, '8', 4, 5],
	[0x61, '68', 2, 5], [0x62], [0x63, '8', 1, 5], [0x64], [0x65, '8', 2, 5], [0x66, '8', 4, 5], [0x69, '8', 0, 5], [0x6a, '8', 4, 5], [0x6c, '8', 3, 5], [0x6e],
	[0x70, '68', 2, 5], [0x71, '8a', 2, 5], [0x74, '8', 4, 5], [0x75, '68', 2, 5], [0x76, '8', 0, 5], [0x77, '8', 4, 5], [0x7e, '68', 1, 5], [0x7f, '678', 1, 5],
	[0x80, '8', 2, 5], [0x81, '678', 1, 5], [0x82, '8', 4, 5], [0x83, '8', 4, 5, 15], [0x84, '8', 1, 5, 17], [0x85, '68', 1, -1, 17], [0x87, '8', 1, -1, 17],
	[0x89, '68', 1, -1, 17], [0x8a, '8', 4, 5, 20], [0x8b, '678', 1, 5, 20], [0x8c, '8', 1, 5, 20], [0x8d, '68', 1, 5, 1], [0x8e, '8', 1, 5, 1], [0x8f, '8', 4, 5, 20],
];
function typeTable(): Uint8Array {
	const entries = Array.from({ length: LAST_TYPE }, (_, i): PubField => {
		const type = i + 1;
		const [, marks, level = 0, order = 0, since = 0] = TYPE_RULES.filter(([from]) => from <= type).at(-1)!;
		if (marks === undefined) return structField(0, [wordField(1, type)]);
		return structField(0, [
			wordField(1, type),
			longField(3, 0x3e80000 | since),
			...[...marks].filter((mark) => mark < '9').map((mark) => trueField(parseInt(mark, 16))),
			...(level ? [wordField(9, level, FT.short)] : []),
			...[...marks].filter((mark) => mark > '9').map((mark) => trueField(parseInt(mark, 16))),
			longField(0x0c, order),
		]);
	});
	return encodeBlock([longField(1, LAST_TYPE), longField(2, VERSION), structField(3, entries, FT.structs)]);
}

const pair = (id: number, first = 0, second = 0): PubField => ({ id, type: FT.pair, data: joinBytes([u32(first), u32(second)]) });
const size = (id: number, width: number, height: number, type: number = FT.struct): PubField => structField(id, [longField(1, width), longField(2, height)], type);

/** Object types without a name in this library. */
const OTHER = { settings: 0x46, lists: 0x4a, guides: 0x4c, output: 0x4f, wizard: 0x54, text: 0x5b, scheme: 0x5c, web: 0x60, views: 0x72, form: 0x77, viewer: 0x7f, theme: 0x8a } as const;
/** Colours besides the first one, which is black. */
const SCHEME = ['5B9BD5', 'ED7D31', '9E9E9E', 'FFC000', '085296', '993366', 'FFFFFF'];
/** Number of the built-in scheme with these colours. */
const OFFICE = 0x42;
const colorValue = (rgb: string): number => {
	const value = parseInt(rgb, 16);
	return ((value & 255) << 16) | (value & 0xff00) | (value >>> 16);
};

export interface CreatePubOptions {
	/** Page width in points; 612 (8.5 inches) by default. */
	readonly width?: number;
	/** Page height in points; 792 (11 inches) by default. */
	readonly height?: number;
	/** Distance of the margin guides from the page edges in points; 36 by default. */
	readonly margin?: number;
	/** Font of the text styles; Calibri by default. */
	readonly fontName?: string;
	/** Size of the `Normal` style in points; 10 by default. */
	readonly fontSizePoints?: number;
}

interface Setup {
	readonly width: number;
	readonly height: number;
	readonly margin: number;
}
function contentsStream({ width, height, margin }: Setup): Uint8Array {
	const objects = new Map<number, PubObject>();
	let last = FIRST;
	const add = (type: number, owner: number, fields: readonly PubField[], revision?: number, marked = true): number => {
		const handle = ++last;
		objects.set(handle, { handle, entry: entryOf(type, owner, 258, revision, marked), fields });
		return handle;
	};
	const own = (id: number, handle: number): PubField => longField(id, handle, FT.own);
	const point = (id: number, side: number, up: number): PubField => {
		const middle = MIDDLES.find((item) => item.field === id)!.value;
		return structField(id, [longField(1, middle - (side * width) / 2), longField(2, middle - (up * height) / 2)]);
	};
	const views = add(OTHER.views, FIRST, []);
	const shapeNames = add(PO.names, FIRST, []);
	const settings = add(OTHER.settings, FIRST, []);
	const wizard = add(OTHER.wizard, FIRST, []);
	/** Page objects own their web settings and web form. */
	const page = (fields: readonly PubField[], place: PubField, away = 0, noted = true): number => {
		const handle = add(PO.page, FIRST, [], 1);
		const web = add(OTHER.web, handle, noted ? [longField(5, 1)] : [], noted ? 1 : undefined, false);
		const form = add(OTHER.form, handle, [longField(0x0c, 2), longField(0x17, 1)], 1, false);
		const own: PubField[] = [point(PAGE.centre, away, away), place, longField(PAGE.web, web, FT.own), longField(PAGE.form, form, FT.own), point(PAGE.scratchCentre, away, away)];
		const all = [...own, ...fields].reduce<PubField[]>((list, field) => withField(list, field.id, field), []);
		objects.set(handle, { ...objects.get(handle)!, fields: all });
		return handle;
	};
	const names = (abbreviation: string, name: string): PubField[] => [textField(PAGE.abbreviation, `${abbreviation}\0`), textField(PAGE.description, `${name}\0`)];
	const master = page([...names('A', 'Master Page A'), longField(PAGE.role, PAGE_ROLE.master)], pair(PAGE.place));
	const plain = [...names('', ''), longField(PAGE.role, PAGE_ROLE.page), longField(PAGE.master, master, FT.link)];
	const first = page(plain, pair(PAGE.place, 2, 0), 0, false);
	const scratch = page(plain, pair(PAGE.place), 1);
	const spare = [page(plain, pair(PAGE.place)), page(plain, pair(PAGE.place))];
	const viewer = add(OTHER.viewer, FIRST, []);
	spare.push(page(plain, pair(PAGE.place)));

	const text = add(OTHER.text, FIRST, [], 1);
	const frames = add(PO.frameIndex, text, []);
	const stories = add(PO.storyIndex, text, []);
	objects.set(text, { ...objects.get(text)!, fields: [own(1, frames), own(2, stories), structField(0x0a, [longField(1, 0x08000000)], FT.point)] });
	const colors = [{ id: 0, type: FT.empty, data: new Uint8Array() }, ...SCHEME.map((rgb) => structField(0, [longField(1, colorValue(rgb))]))];
	const scheme = add(OTHER.scheme, FIRST, [longField(1, colors.length), { id: 2, type: FT.array, fields: colors }, longField(3, OFFICE), textField(6, 'Office\0')], 1);
	const printing = add(PO.printing, FIRST, [], 0x14);
	const output = add(OTHER.output, printing, [
		structField(2, [structField(0, [structField(2, [longField(1, -1)], FT.point)])], FT.array),
		longField(3, 304800), longField(4, 243), longField(0x0c, 3175), longField(0x0d, 3175), longField(0x0e, 70), trueField(0x0f), trueField(0x10), trueField(0x11),
	], 1);
	/** Publisher refuses a publication without its two printer records; neither has to name a printer. */
	const printer = structField(0, [
		wordField(1, 1), size(2, width, height, FT.point), wordField(3, 15), wordField(5, 0, FT.short), trueField(6),
		...[8, 9, 0x0a].map((id) => textField(id, '\0')), { id: 0x0e, type: FT.blob, data: new Uint8Array(2) },
	]);
	objects.set(printing, {
		...objects.get(printing)!,
		fields: [
			longField(1, 2), structField(2, [printer, printer], FT.structs), own(3, output), trueField(0x0a), longField(0x0b, 1), ...(width > height ? [longField(LANDSCAPE, 1)] : []), longField(0x10, 18 * EMU),
			trueField(0x17), trueField(0x18), trueField(0x1a), trueField(0x1c), trueField(0x1d), wordField(0x22, 0), wordField(0x23, 0),
		],
	});
	const guide = (at: number, mark: number): PubField => structField(0, [longField(1, at), trueField(mark), trueField(4)]);
	const guides = [guide(margin, 3), guide(width - margin, 2), guide(margin, 3), guide(height - margin, 2)];
	const layout = add(OTHER.guides, master, [
		longField(1, guides.length), { id: 2, type: FT.array, fields: guides }, size(3, width, height),
		longField(4, 45720), longField(5, 45720), wordField(6, 2), wordField(7, 2), ...[8, 9, 0x0a, 0x0b].map((id) => longField(id, 152400)),
	], 0x0f);
	objects.set(master, { ...objects.get(master)!, fields: withField(objects.get(master)!.fields!, PAGE.guides, own(PAGE.guides, layout)) });
	const lists = add(OTHER.lists, FIRST, []);
	const theme = add(OTHER.theme, FIRST, []);

	const document: PubField[] = [
		own(DOC.printing, printing), own(4, lists), trueField(8), size(DOC.size, width, height), own(DOC.names, shapeNames), own(0x19, settings), own(0x1a, views),
		own(0x20, text), own(0x21, wizard), own(DOC.scheme, scheme), longField(DOC.pageCount, 1), { id: 0x2a, type: FT.guid, data: new Uint8Array(16) },
		wordField(0x2c, 5), wordField(DOC.masterCount, 1), longField(0x31, viewer, FT.link), trueField(0x39, FT.none), longField(0x3c, 1), longField(0x41, 0),
		own(0x44, theme), trueField(0x4d),
	];
	objects.set(FIRST, {
		handle: FIRST,
		entry: [wordField(2, PO.document), wordField(6, 0x1002, FT.short), trueField(8), wordField(0x0b, 0x17)],
		fields: withChildren(document, [master, first, scratch, ...spare], 1, DOC.pages),
	});
	const head = new Uint8Array(44);
	head.set([0xe8, 0xac, 0x2c, 0, 0xe8, 3, 0x0a, 0]);
	const view = viewOf(head);
	view.setUint32(0x0c, 0x100001a, true);
	for (const at of [0x22, 0x24]) view.setUint16(at, 16, true);
	return encodeContents({
		head,
		header: [
			wordField(1, 0xace8), longField(2, FIRST, FT.link), ...[3, 4, 5, 7].map((id) => longField(id, VERSION)), longField(8, 0), textField(9, 'publication.pub\0'),
			longField(0x0a, 0, FT.position), longField(0x0b, 0, FT.position), wordField(0x0c, 1), ...[0x0d, 0x0e, 0x0f, 0x10].map((id) => longField(id, BUILD)),
		],
		types: typeTable(),
		reserved: Array.from({ length: FIRST }, () => ({ id: 0, type: FT.empty, data: new Uint8Array() })),
		objects,
		trailer: [longField(1, 0), longField(2, 0), structField(3, [], FT.structs)],
		slots: last + 1,
	});
}

type Look = readonly (readonly [property: number, value: number])[];
const properties = (type: number, look: Look): ArtNode => atom(type, joinBytes(look.flatMap(([id, value]) => [u16(id), u32(value)])), look.length, 3);
const each = (ids: readonly number[], value: number): Look => ids.map((id) => [id, value]);
const MARGINS = each([0x81, 0x82, 0x83, 0x84], 36576);
const WRAPPING = each([0x384, 0x385, 0x386, 0x387], 36576);
const LINE_REST: Look = [[0x201, 0x08000000], [0x285, 0], [0x2cb, 0], [0x2cc, 0], [0x2ce, 0], [0x2cf, 0], ...WRAPPING];
const EXTRUSION = each([0x295, 0x296, 0x297, 0x298, 0x299, 0x29a], 0);
/** Line colours of the four sides and of the columns. */
const SIDES: Look = [0x540, 0x580, 0x5c0, 0x600, 0x640].flatMap((id): Look => [[id, 0x08000000], [id + 2, 0x08000007]]);

function escherStream(): Uint8Array {
	const cluster = 0x400;
	const info = (instance: number, id: number, flags: number): ArtNode => ({ version: 2, instance, type: ART.info, data: joinBytes([u32(id), u32(flags)]) });
	const drawing = (instance: number, shapes: readonly ArtNode[], behind: readonly ArtNode[] = []): ArtNode => {
		const base = instance * cluster;
		const root = container(ART.shape, [atom(ART.bounds, new Uint8Array(16), 0, 1), info(0, base, 5)]);
		const count = 1 + shapes.length;
		return container(ART.drawing, [atom(ART.drawingInfo, joinBytes([u32(count), u32(base + count + behind.length - 1)]), instance), container(ART.shapes, [root, ...shapes]), ...behind]);
	};
	const background = container(ART.shape, [info(1, 0x801, 0xc00), properties(ART.properties, [[0x304, 9], [0x33f, 0x10001]]), properties(ART.tertiary, [[0x1ff, 0x400040]])]);
	const anchor = (fields: readonly PubField[]): ArtNode => ({ ...clientRecord(ART.anchor, fields), instance: CLIENT_STAMP });
	/** What the cell fills and borders of tables start from. */
	const cellFill = container(ART.shape, [
		info(1, 0xc01, 0xa00),
		properties(ART.properties, [...MARGINS, [0x181, 0xffffffff], [0x1bf, 0x1f000c], [0x1c0, 0x08000000], [0x1c2, 0x08000007], [0x1cb, 0x6338], [0x1ff, 0x80008], ...LINE_REST]),
		properties(ART.tertiary, [[0x1bf, 0x600000], [0x1ff, 0x400000], ...EXTRUSION, ...SIDES]),
		anchor([]),
	]);
	const cellLine = container(ART.shape, [
		info(20, 0xc02, 0xa00),
		properties(ART.properties, [...MARGINS, [0x1bf, 0x100000], [0x1c0, 0xffffffff], [0x1c2, 0x08000007], [0x1cb, 0], [0x1ff, 0x80000], ...LINE_REST]),
		properties(ART.tertiary, [...EXTRUSION, ...SIDES]),
		anchor([longField(1, 1)]),
	]);
	const group = container(ART.group, [
		atom(ART.groupInfo, joinBytes([0xc03, 4, 5, 3, 1, 1, 2, 2, 3, 3].map(u32))),
		properties(ART.properties, [
			...MARGINS, [0x180, 0], [0x181, 0x08000001], [0x183, 0x08000007], [0x1bf, 0x100010], [0x1c0, 0x08000000], [0x1c2, 0x08000007], [0x1cb, 0x6338],
			[0x1d7, 2], [0x1ff, 0x80008], ...LINE_REST,
		]),
		properties(ART.tertiary, [[0x1ff, 0x400000], ...EXTRUSION, ...SIDES]),
		atom(ART.recentColors, joinBytes([0x08000001, 0x08000000, 0x08000004, 0x100000f7].map(u32)), 4),
	]);
	return encodeEscher({
		group,
		drawings: [
			{ number: 2, node: drawing(3, [cellFill, cellLine]) },
			{ number: BACKGROUND_DRAWING, node: drawing(2, [], [background]) },
			{ number: PAGE_DRAWING, node: drawing(1, []) },
		],
	});
}

/** Built-in styles: number, size as a multiple of the normal one, bold, space before and after in points. */
const STYLES: readonly (readonly [number: number, scale: number, bold: boolean, before: number, after: number])[] = [
	[1, 1, false, 0, 0], [2, 1.6, true, 12, 4], [3, 1.4, true, 10, 4], [4, 1.2, true, 8, 4], [63, 2.8, false, 0, 6], [67, 1, false, 0, 6],
];
/** Scripts besides Latin that the list of fonts of a run names. */
const SCRIPTS = [1, 2, 3, 4, 0x2a, 0x2c];
const COMPLEX_SIZE = 0x39;
function quillStream(fontName: string, points: number): Uint8Array {
	const long = (id: number, value: number): PubField => longField(id, value, FT.long | QUILL);
	const struct = (id: number, fields: readonly PubField[]): PubField => structField(id, fields, FT.struct | QUILL);
	const styles = STYLES.map(([number, scale, bold, before, after], i): StoredStyle => {
		const height = Math.round(points * scale * 2) * (EMU / 2);
		return {
			label: '',
			number,
			character: [
				...(bold ? [trueField(CP.bold, FT.true | QUILL)] : []),
				long(CP.size, height),
				struct(CP.fonts, SCRIPTS.map((script) => structField(script, [wordField(0, 0)]))),
				long(COMPLEX_SIZE, height),
				struct(CP.color, [long(0, 0)]),
			].sort((a, b) => a.id - b.id),
			paragraph: [...(before ? [long(PP.before, before * EMU)] : []), ...(after ? [long(PP.after, after * EMU)] : [])],
			ownCharacter: [],
			ownParagraph: [],
			base: -1,
			next: i,
		};
	});
	const chunk = (name: string, data: Uint8Array): QuillChunk => ({ name, index: 0, tag: 1, format: name, data });
	const color = (value: number, inherited: boolean): Uint8Array =>
		encodeBlock([
			long(1, value),
			...(inherited ? [long(2, -1), long(3, 0x20000000), long(4, -1), long(5, -1)] : []),
			{ id: 6, type: FT.blob | QUILL, data: new Uint8Array(2) },
		]);
	const nameBytes = textField(0, fontName).data!;
	/** An empty list; the last word is the number of bytes that follow the text of an item. */
	const emptyList = joinBytes([0, 0, 4, 4, 0].map(u32));
	const head = new Uint8Array(24);
	head.set([...'CHNKINK '].map((letter) => letter.charCodeAt(0)));
	head.set([4, 0, 7, 0, 0, 0, 0, 3, 0, 2], 8);
	const empty: PubQuill = {
		head,
		chunks: [
			chunk('STSH', emptyList),
			chunk('SGP', u32(4)),
			chunk('INK', joinBytes([u16(116), u16(116)])),
			chunk('FONT', writeList(emptyList, [joinBytes([u16(fontName.length), nameBytes, u32(0)])])),
			chunk('PL', joinBytes([u32(2), u32(40), u32(0), color(0x08000000, true), color(0, false)])),
		],
		text: '',
		stories: [],
		lastStoryId: 1,
		paragraphs: [],
		characters: [],
	};
	return encodeQuill(writeStoredStyles(empty, styles));
}

const PUBLISHER_CLSID = Uint8Array.of(1, 0x12, 2, 0, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0x46);
const QUILL_CLSID = Uint8Array.of(0xda, 0xf6, 0xc8, 8, 0x9d, 0x96, 0xd1, 0x11, 0x8e, 2, 0, 0xc0, 0x4f, 0xb6, 0xfe, 0xce);
const ansi = (text: string): Uint8Array => Uint8Array.from([...`${text}\0`].map((letter) => letter.charCodeAt(0)));
/** `CompObjStream` of [MS-OLEDS] 2.3.8; `format` is the clipboard format, by name or by number. */
function classInfo(clsid: Uint8Array, name: string, format: string | number): Uint8Array {
	const label = ansi(name);
	const clipboard = typeof format === 'string' ? [u32(format.length + 1), ansi(format)] : [u32(0xffffffff), u32(format)];
	return joinBytes([Uint8Array.of(1, 0, 0xfe, 0xff, 3, 0x0a, 0, 0), u32(0xffffffff), clsid, u32(label.length), label, ...clipboard, u32(0), u32(0x71b239f4), u32(0), u32(0), u32(0)]);
}

export function buildPublication(options: CreatePubOptions): Uint8Array {
	const { width = 612, height = 792, fontName = 'Calibri', fontSizePoints = 10 } = options;
	const [w, h] = [width, height].map((side) => Math.round(side * EMU)) as [number, number];
	for (const side of [w, h]) if (!(side >= SIDE.least && side <= SIDE.most)) refusePub('A page side must be 0.1 to 240 inches');
	const margin = Math.round((options.margin ?? Math.min(36, width / 4, height / 4)) * EMU);
	if (!(margin >= 0 && margin * 2 < Math.min(w, h))) refusePub('The margins leave no room on the page');
	if (typeof fontName !== 'string' || !fontName || fontName.length > 31 || /\p{Cc}/u.test(fontName)) refusePub('Font name must have 1 to 31 characters');
	if (!(fontSizePoints >= 0.5 && fontSizePoints <= 300)) refusePub('Font size must be 0.5 to 300 points');
	return buildCompoundFile(
		[
			{ path: ['Objects'] },
			{ path: ['Quill'] },
			{ path: ['Quill', 'QuillSub'], clsid: QUILL_CLSID },
			{ path: ['Escher'] },
			{ path: ['Escher', 'EscherStm'], data: escherStream() },
			{ path: ['Escher', 'EscherDelayStm'], data: new Uint8Array() },
			{ path: ['Quill', 'QuillSub', '\u0001CompObj'], data: classInfo(QUILL_CLSID, 'Quill96 Story Group Class', 1) },
			{ path: ['Quill', 'QuillSub', 'CONTENTS'], data: quillStream(fontName, fontSizePoints) },
			{ path: ['VBA'] },
			{ path: ['Envelope'], data: new Uint8Array() },
			{ path: ['\u0003Internal'], data: joinBytes([u32(0x10000), u32(0), u32(0)]) },
			{ path: ['Contents'], data: contentsStream({ width: w, height: h, margin }) },
			{ path: ['\u0001CompObj'], data: classInfo(PUBLISHER_CLSID, 'Microsoft Publisher 3.0', 'MSPublisher.3') },
			{ path: ['\u0005SummaryInformation'], data: createOlePropertySetStream() },
			{ path: ['\u0005DocumentSummaryInformation'], data: createOlePropertySetStream(FMTID_DOCUMENT_SUMMARY_INFORMATION) },
		],
		{ rootClsid: PUBLISHER_CLSID },
	);
}
