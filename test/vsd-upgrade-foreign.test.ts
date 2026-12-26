import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildCompoundFile, listCompoundFile, parseVsd, upgradeVsd } from '../src/index.js';
import { readVsdRecordCells, vsdCellLayout } from '../src/vsd-cells.js';
import { readVsdChunks, type VsdChunk } from '../src/vsd-chunks.js';
import { readVsdDrawing, type VsdBlock } from '../src/vsd-reader.js';
import {
	adoptChunks,
	appendBytes,
	chunk5,
	chunkBytes,
	editLegacyBlocks,
	head5,
	join,
	narrowChunks,
	pack5,
	pointerTo,
	setPointer,
	setPointer5,
	shapesOf,
	shapeTable,
	table5,
	viewOf,
	visioStream,
	withVisioStream,
	words,
	type LegacyChunk,
} from './helpers/vsd-legacy.js';

const open = (path: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${path}.vsd`, import.meta.url)));
const VERSION6 = open('vsd-legacy/v6-non-utf16le');
const VERSION5 = open('vsd-legacy/v5_Connection_Types');
const PLAN6 = open('vsd-legacy/Visio6PlanWithDimensions');
const NATIVE = readVsdDrawing(open('vsd/native-foreign'));
const LINKS = readVsdDrawing(open('vsd/native-extras'));
/** A string of the sample of version 6 that has a text, and those after it. */
const FIRST_NAME = 10;
const PAGE = 0x15;
const IMAGE = 0x98;
const PICTURE = 0x0c;
const OBJECT = 0x0d;
const PIECE = 0x1f;
const PRINT = 0xc8;

const pagesOf = (blocks: readonly VsdBlock[]): VsdBlock[] => blocks.filter(({ type, parent }) => type === PAGE && parent?.type === 0x27);
const PICTURES = adoptChunks(narrowChunks(pagesOf(NATIVE.blocks)[0]!.bytes), FIRST_NAME);
const SETTINGS = adoptChunks(narrowChunks(pagesOf(NATIVE.blocks)[1]!.bytes), FIRST_NAME);

const withPage = (chunks: readonly LegacyChunk[]): Uint8Array =>
	editLegacyBlocks(VERSION6, ({ path }) => (/\/27#\d+\/15#0$/.test(path) ? chunkBytes(chunks) : undefined));

const upgraded = (bytes: Uint8Array): VsdBlock[] => readVsdDrawing(upgradeVsd(bytes).document.getBytes()).blocks;

/** Bytes of a record. Its formulas come in the order of their kinds and cells: which cells depend on
 * others stands between the formulas in what Visio saves, and behind them here. */
function text({ type }: VsdChunk, data: Uint8Array): string {
	const hex = (from: number, to: number): string => Buffer.from(data.subarray(from, to)).toString('hex');
	const { blocks } = vsdCellLayout(type) ? readVsdRecordCells(type, data) : { blocks: [] };
	if (!blocks.length) return hex(0, data.length);
	const parts = blocks.map(({ kind, offset, length }) => `${kind} ${hex(offset, offset + length)}`);
	return [hex(0, blocks[0]!.offset), ...parts.sort()].join(' ');
}

/** Records of some kinds below each shape of a stream. */
function records(bytes: Uint8Array, types: readonly number[]): Map<number, string[]> {
	const result = new Map<number, string[]>();
	let shape: VsdChunk | undefined;
	for (const chunk of readVsdChunks(bytes)) {
		if ([0x46, 0x47, 0x48, 0x4e].includes(chunk.type)) shape = chunk;
		if (!shape || !types.includes(chunk.type)) continue;
		result.set(shape.id, [...(result.get(shape.id) ?? []), `${chunk.type.toString(16)} ${text(chunk, bytes.slice(chunk.start, chunk.start + chunk.length))}`]);
	}
	return result;
}

/** Points the last shape of a master of the sample to a table of blocks. */
function withMaster(file: Uint8Array, shape: LegacyChunk['id']): Uint8Array {
	const item = shapesOf(PICTURES).find(({ chunk }) => chunk.id === shape)!;
	const table = shapeTable(item, appendBytes(file, new Uint8Array(0)).offset);
	return setPointer(appendBytes(file, table.bytes).file, '14/1d#8/1e#8', 5, pointerTo(0x4e, table.offset, table.length, 0x50));
}

const unknown = 'drawing settings of an unknown kind';

describe('pictures and objects of VSD versions 5 and 6', () => {
	it('stores metafiles, cropped pictures and objects as Visio 16 does', () => {
		const file = withPage(PICTURES);
		expect(parseVsd(file).version).toBe(6);
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([unknown]);
		const types = [IMAGE, PICTURE, OBJECT, PIECE];
		const own = records(pagesOf(readVsdDrawing(document.getBytes()).blocks)[0]!.bytes, types);
		const native = records(pagesOf(NATIVE.blocks)[0]!.bytes, types);
		expect([...native.keys()]).toEqual([1, 2, 3, 4, 5, 6, 7]);
		// The gamma of bitmaps is new since, and zero in what Visio makes of old ones.
		const gamma = (items: Map<number, string[]>) =>
			[...items].map(([id, list]) => [id, list.map((text) => text.replace(/(01000000)21.{16}/, '$1gamma'))]);
		expect(gamma(own)).toEqual(gamma(native));
		expect(document.page(0).shapes.map(({ kind }) => kind)).toEqual(new Array(7).fill('foreign'));
	});

	it('takes over pictures and objects of masters, which are tables of blocks', () => {
		for (const [shape, types] of [[5, [IMAGE, PICTURE]], [7, [IMAGE, OBJECT, PIECE]]] as const) {
			const file = withMaster(VERSION6, shape);
			const { document, lost } = upgradeVsd(file);
			expect(lost).toEqual([unknown]);
			expect(document.master(8).shapes.map(({ kind }) => kind)).toEqual(['foreign']);
			const block = readVsdDrawing(document.getBytes()).blocks.find(({ type }) => type === 0x4e)!;
			expect([...records(block.bytes, types).values()][0]).toEqual(records(pagesOf(NATIVE.blocks)[0]!.bytes, types).get(shape));
		}
	});

	it('keeps an instance that shows the picture of its master', () => {
		const chunks = PICTURES.filter(({ type }) => type !== PICTURE).map((chunk) => {
			if (chunk.type !== 0x4e || chunk.id !== 5) return chunk;
			const data = chunk.data.slice();
			[[10, 0], [14, 5], [18, 8], [26, 5]].forEach(([at, value]) => viewOf(data).setUint32(at!, value!, true));
			return { ...chunk, data };
		});
		const { document, lost } = upgradeVsd(withMaster(withPage(chunks), 5));
		const shape = document.page(0).shape(5);
		expect([shape.kind, shape.masterPageId, shape.masterShapeId]).toEqual(['foreign', 8, 5]);
		// The other pictures have neither data nor a master.
		expect(document.page(0).shape(1).kind).toBe('shape');
		expect(lost).toContain('pictures and objects that cannot be read, now frames');
	});

	const change = (shape: number, type: number, edit: (data: Uint8Array) => Uint8Array): LegacyChunk[] => {
		let current = 0;
		let done = false;
		return PICTURES.map((chunk) => {
			if (chunk.type === 0x4e) current = chunk.id;
			if (done || current !== shape || chunk.type !== type) return chunk;
			done = true;
			return { ...chunk, data: edit(chunk.data.slice()) };
		});
	};
	it.each([
		['a metafile without its signature', change(1, PICTURE, (data) => data.fill(0, 40, 44))],
		['a cut metafile', change(2, PICTURE, (data) => data.subarray(0, 10))],
		['a bitmap without a header', change(3, PICTURE, (data) => data.fill(9, 0, 4))],
		['a kind that no sample has', change(1, IMAGE, (data) => data.fill(9, 36, 37))],
		['an object that is neither stored, linked nor a control', change(7, IMAGE, (data) => data.fill(4, 38, 39))],
		['an object of OLE 1', change(7, IMAGE, (data) => data.fill(0, 39, 40))],
		['an object with another size', change(7, OBJECT, (data) => data.fill(0xff, 8, 11))],
		['an object that is no compound file', change(7, PIECE, (data) => data.fill(0, 0, 8))],
		['a short piece of an object', change(7, PIECE, (data) => data.subarray(0, 100))],
		['a record without its end', change(2, IMAGE, (data) => data.subarray(0, 59))],
	])('leaves a frame for %s', (_, chunks) => {
		const { document, lost } = upgradeVsd(withPage(chunks));
		expect(lost).toContain('pictures and objects that cannot be read, now frames');
		expect(document.page(0).shapes.filter(({ kind }) => kind === 'foreign').length).toBe(6);
		expect(parseVsd(document.getBytes()).page(0).shapes.length).toBe(7);
	});

	it.each([['a link', 1, 0xc0], ['an object that updates itself', 2, 0xc0], ['a control', 8, 0x80]])('keeps %s, which Visio 16 stores in the same form', (_, kind, high) => {
		const { document, lost } = upgradeVsd(withPage(change(7, IMAGE, (data) => data.fill(kind, 38, 39).fill(high, 39, 40))));
		expect(lost).toEqual([unknown]);
		const [image, , ...pieces] = records(pagesOf(readVsdDrawing(document.getBytes()).blocks)[0]!.bytes, [IMAGE, OBJECT, PIECE]).get(7)!;
		expect(image!.slice(3 + 72, 3 + 80)).toBe(`0200${Buffer.from([kind, high]).toString('hex')}`);
		expect(pieces.length).toBeGreaterThan(0);
	});

	/** The image record of a metafile that fills its shape, without formulas. */
	const image5 = (kind: number, flags: number): Uint8Array => {
		const data = new Uint8Array(62);
		for (const [i, value] of [0, 0, 2, 1].entries()) {
			data[i * 9] = 0x40;
			viewOf(data).setFloat64(i * 9 + 1, value, true);
		}
		data.set([kind, 0, flags & 0xff, flags >>> 8, 200, 0, 100, 0], 36);
		data[59] = 1;
		return data;
	};
	const transform5 = (): Uint8Array => {
		const data = new Uint8Array(69);
		for (const [i, value] of [3, 3, 2, 1, 1, 0.5].entries()) {
			data[i * 9] = 0x40;
			viewOf(data).setFloat64(i * 9 + 1, value, true);
		}
		data[54] = 0x50;
		return data;
	};
	const nativePicture = PICTURES.find(({ type }) => type === PICTURE)!.data;
	const properties5 = (image: Uint8Array): Uint8Array => pack5([{ type: 0x9b, data: transform5() }, { type: IMAGE, data: image }]);

	it.each([0, 4])('takes over a metafile of kind %i of version 5', (kind) => {
		const added = join(
			chunk5(0x4e, 15, 1, head5()),
			chunk5(0x68, 0, 2, properties5(image5(kind, 8))),
			chunk5(PICTURE, 1, 2, nativePicture),
		);
		const file = editLegacyBlocks(VERSION5, ({ path, data }) => {
			if (!/\/27#\d+\/15#\d+$/.test(path)) return undefined;
			// In place of the last box, which has a place in the order of the page.
			let [start, end] = [-1, 0];
			while (end + 12 <= data.length && viewOf(data).getUint16(end, true)) {
				if (start >= 0 && data[end + 4]! <= 1) break;
				if (viewOf(data).getUint16(end, true) === 0x48 && viewOf(data).getUint16(end + 2, true) === 15) start = end;
				end += 12 + viewOf(data).getUint32(end + 8, true);
			}
			return join(data.subarray(0, start), added, data.subarray(end));
		});
		expect(parseVsd(file).version).toBe(5);
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([]);
		expect(document.page(0).shape(15)).toMatchObject({ kind: 'foreign', transform: { width: 2, height: 1 } });
		const [image, picture] = records(pagesOf(readVsdDrawing(document.getBytes()).blocks)[0]!.bytes, [IMAGE, PICTURE]).get(15)!;
		expect(image!.slice(3 + 72, 3 + 80)).toBe('04000800');
		expect(picture).toBe(`c ${Buffer.from(nativePicture).toString('hex')}`);
	});

	it('takes over an object of version 5', () => {
		const pieces = PICTURES.filter(({ type }) => type === PIECE).map(({ data }) => ({ type: PIECE, data }));
		const size = viewOf(PICTURES.find(({ type }) => type === OBJECT)!.data).getUint32(8, true);
		const start = appendBytes(VERSION5, new Uint8Array(0)).offset;
		const object = table5(join(words(size, pieces.length), new Uint8Array(10)), start, pieces);
		const head = head5();
		const shape = table5(head, start + object.bytes.length, [
			{ type: 0x68, data: properties5(image5(2, 0x8002)) },
			{ type: PICTURE, data: new Uint8Array(0) },
		]);
		// The pointer of the object goes in the place of the empty block.
		const pointer = shape.table - start - object.bytes.length + 32 + 16;
		shape.bytes.set(join(Uint8Array.of(OBJECT, 0, 0x50, 0), words(0, object.table, start + object.bytes.length - object.table)), pointer);
		const all = join(object.bytes, shape.bytes);
		const end = start + all.length;
		const master = readVsdDrawing(VERSION5, true).blocks.find(({ type, parent }) => type === 0x48 && parent?.type === 0x1e)!;
		const file = setPointer5(appendBytes(VERSION5, all).file, `14/1d#8/1e#${master.parent!.index}`, master.index, {
			type: 0x4e,
			offset: shape.table,
			length: end - shape.table,
			format: 0x50,
		});
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([]);
		const block = readVsdDrawing(document.getBytes()).blocks.find(({ type }) => type === 0x4e)!;
		const types = [OBJECT, PIECE];
		expect([...records(block.bytes, types).values()]).toEqual([records(pagesOf(NATIVE.blocks)[0]!.bytes, types).get(7)]);
	});
});

describe('rows and texts of VSD versions 5 and 6', () => {
	it('takes over shape data texts, named connection points and controls with tips', () => {
		const file = withPage(SETTINGS);
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([unknown]);
		const types = [0x10, 0x11, 0x12, 0xb9, 0xa2];
		const own = records(pagesOf(readVsdDrawing(document.getBytes()).blocks)[0]!.bytes, types);
		expect(own).toEqual(records(pagesOf(NATIVE.blocks)[1]!.bytes, types));
		// The geometry names the connection point; its name is another string now.
		const names = readVsdDrawing(document.getBytes()).blocks.filter(({ type }) => type === 0x33);
		expect(names.length).toBeGreaterThan(1);
	});

	const links = adoptChunks(narrowChunks(pagesOf(LINKS.blocks)[2]!.bytes), FIRST_NAME);
	it('reads and takes over hyperlinks of version 6', () => {
		const file = withPage(links);
		const old = parseVsd(file);
		const [site, quoted] = old.page(0).shape(1).hyperlinks;
		expect(site).toMatchObject({ description: 'Example', address: 'https://example.invalid/a', newWindow: false });
		expect(quoted).toMatchObject({
			address: 'https://example.invalid/?q="x"',
			subAddress: 'part',
			extraInfo: 'a=1',
			frame: 'main',
			sortKey: 'k9',
			newWindow: true,
			isDefault: true,
		});
		expect(old.page(0).hyperlinks.map(({ address }) => address)).toEqual(['https://example.invalid/page']);
		const { document } = upgradeVsd(file);
		expect(document.page(0).shape(1).hyperlinks).toEqual([site, quoted]);
		expect(document.page(0).hyperlinks).toEqual(old.page(0).hyperlinks);
		document.page(0).shape(1).setHyperlink(site!.name, { address: 'https://example.invalid/b' });
		expect(parseVsd(document.getBytes()).page(0).shape(1).hyperlinks[0]!.address).toBe('https://example.invalid/b');
	});

	it('has no sort key where an old record has none', () => {
		const old = links.map((chunk) => {
			if (chunk.type !== 0xc4 || chunk.id !== 1) return chunk;
			const data = chunk.data.slice();
			viewOf(data).setUint32(34, 0, true);
			return { ...chunk, data: data.subarray(0, data.length - 10) };
		});
		expect(parseVsd(withPage(old)).page(0).shape(1).hyperlinks[0]!.sortKey).toBe('');
	});

});

describe('settings of VSD versions 5 and 6', () => {
	const top = (blocks: readonly VsdBlock[], type: number): VsdBlock | undefined =>
		blocks.find((block) => block.type === type && block.parent && !block.parent.parent);
	const setup = (margins: readonly number[], scales: readonly number[], sheets: readonly number[], switches: readonly number[] = []): Uint8Array =>
		editLegacyBlocks(VERSION6, ({ type, path, data }) => {
			if (type !== 0x26 || path.split('/').length !== 2) return undefined;
			const next = data.slice();
			const view = viewOf(next);
			margins.forEach((value, i) => view.setFloat64(1 + i * 9, value, true));
			scales.forEach((value, i) => view.setFloat64(41 + i * 9, value, true));
			sheets.forEach((value, i) => view.setUint16(60 + i * 2, value, true));
			switches.forEach((value, i) => view.setUint16([36, 38, 58][i]!, value, true));
			return next;
		});
	const all = (value: number, count: number): number[] => new Array<number>(count).fill(value);

	it('gives the pages the print setup of the drawing', () => {
		const { document, lost } = upgradeVsd(setup(all(0.5, 4), all(80, 2), all(2, 2)));
		expect(lost).toEqual([unknown]);
		const page = pagesOf(readVsdDrawing(document.getBytes()).blocks)[0]!;
		const [record] = records(page.bytes, [PRINT]).get(0)!;
		const margin = '3f000000000000e03f';
		const scale = '9a9999999999e93f';
		expect(record).toBe(`c8 ${margin.repeat(4)}${scale.repeat(2)}020002000001090007${'00'.repeat(7)}01ff0703`);
	});

	it('keeps each margin, centring and the number of sheets', () => {
		const { document, lost } = upgradeVsd(setup([0.1, 0.2, 0.3, 0.4], all(100, 2), [3, 2], [1, 0, 1]));
		expect(lost).toEqual([unknown]);
		const page = document.pages[0]!;
		const cells = { PageTopMargin: 0.1, PageBottomMargin: 0.2, PageLeftMargin: 0.3, PageRightMargin: 0.4, PagesX: 3, PagesY: 2, CenterX: true, CenterY: false, OnPage: true, PaperKind: 9 };
		for (const [name, value] of Object.entries(cells)) expect(Number(page.cell(name).value), name).toBe(Number(value));
	});

	it('leaves a usual print setup out and names one that it does not know', () => {
		// The printer of this one is set to the paper of a new page.
		expect(records(pagesOf(upgraded(PLAN6))[0]!.bytes, [PRINT]).size).toBe(0);
		for (const file of [
			setup(all(0.25, 4), [100, 50], all(1, 2)),
			setup(all(0.25, 4), all(100, 2), all(1, 2), [2]),
			setup(all(Number.NaN, 4), all(100, 2), all(1, 2)),
			setup(all(0.25, 4), all(100, 2), all(0, 2)),
		]) {
			expect(upgradeVsd(file).lost).toContain('print setup');
		}
	});

	it('takes over printer, events and windows', () => {
		const old = readVsdDrawing(PLAN6, true).blocks;
		const blocks = upgraded(PLAN6);
		for (const type of [0x1b, 0x1c]) {
			expect(top(blocks, type)!.bytes.subarray(4)).toEqual(top(old, type)!.bytes.subarray(top(old, type)!.format & 2 ? 4 : 0));
		}
		const text = ({ bytes }: VsdBlock, from: number): string => Buffer.from(bytes.subarray(4 + from)).toString('utf16le');
		const events = blocks.filter(({ type }) => type === 0x2f);
		expect(events.map((event) => [viewOf(event.bytes).getUint32(4, true), viewOf(event.bytes).getUint16(8, true), text(event, 8)])).toEqual([
			[38, 1, 'AEC\0/INITIALIZE=\0'],
			[39, 2, 'AEC\0/INITIALIZE=\0'],
			[160, 1, 'AM\x007\0'],
			[161, 2, 'AM\x007\0'],
			[206, 2, 'AutoSpaceOptions\0\0'],
		]);
		const windows = blocks.filter(({ type }) => type === 0x2a);
		expect(windows.map(({ bytes }) => bytes[6])).toEqual([0x15, 0x1d]);
		expect(viewOf(windows[0]!.bytes).getFloat64(34, true)).toBe(1.25);
		expect(text(windows[1]!, 227)).toBe('C:\\Visio6\\Solutions\\Office Layout\\Office Layout Shapes.VSS\0');
	});

	it('gives version 5 the same windows and events as version 6', () => {
		const five = upgraded(open('vsd-legacy/Visio5PlanWithDimensions'));
		const six = upgraded(PLAN6);
		const texts = (blocks: readonly VsdBlock[], type: number) => blocks.filter((block) => block.type === type).map(({ bytes }) => Buffer.from(bytes).toString('hex'));
		expect(texts(five, 0x2f)).toEqual(texts(six, 0x2f));
		// The view stands at another place, and the older file has less about the rulers.
		expect(texts(five, 0x2a)[1]).toBe(texts(six, 0x2a)[1]);
	});

	it('leaves out windows of a kind it does not know, and events with other actions', () => {
		const odd = editLegacyBlocks(PLAN6, ({ type, data }) => {
			if (type !== 0x2a && type !== 0x2f) return undefined;
			const next = data.slice();
			if (type === 0x2a) next[2] = 0x1e;
			else next[6] = 3;
			return next;
		});
		const { document, lost } = upgradeVsd(odd);
		expect(lost).toEqual(['events of add-ons', 'open stencils and other windows', 'the VBA project']);
		expect(readVsdDrawing(document.getBytes()).blocks.filter(({ type }) => type === 0x2a).length).toBe(1);
	});

	it('takes over custom XML that stands beside the drawing', () => {
		const { nodes, options } = listCompoundFile(PLAN6);
		const item = ['MsoDataStore', 'AAAAAAAAAAAAAAAAAAAAAAAAAA=='];
		const data = new TextEncoder().encode('<a/>');
		const file = buildCompoundFile([...nodes, { path: item.slice(0, 1) }, { path: item }, { path: [...item, 'Item'], data }, { path: ['Other'], data }], options);
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual(['other streams of the file', 'the VBA project']);
		const streams = listCompoundFile(document.getBytes()).nodes;
		expect(streams.find(({ path }) => path.join('/') === [...item, 'Item'].join('/'))!.data).toEqual(data);
		expect(streams.some(({ path }) => path[0] === 'Other')).toBe(false);
	});

	it('takes over custom XML whose storage name has a letter without a capital', () => {
		const { nodes, options } = listCompoundFile(PLAN6);
		const path = ['MsoDataStore', 'AAA\u00df', 'Item'];
		const data = new TextEncoder().encode('<a/>');
		const { document, lost } = upgradeVsd(buildCompoundFile([...nodes, { path, data }], options));
		expect(lost).toEqual(['the VBA project']);
		expect(listCompoundFile(document.getBytes()).nodes.find((node) => node.path.join('/') === path.join('/'))!.data).toEqual(data);
	});

	it('takes over data of programs', () => {
		const data = NATIVE.blocks.find(({ type }) => type === 0xd1)!.bytes.slice(4);
		const place = readVsdDrawing(VERSION6, true).blocks.find(({ type }) => type === 0x43)!.index;
		const put = (bytes: Uint8Array): Uint8Array => {
			const { file, offset } = appendBytes(VERSION6, bytes);
			return setPointer(file, '14', place, pointerTo(0xd1, offset, bytes.length, 0x40));
		};
		expect(top(upgraded(put(data)), 0xd1)!.bytes.subarray(4)).toEqual(data);
		expect(upgradeVsd(put(new Uint8Array(20).fill(7))).lost).toContain('data of programs');
	});
});

describe('damaged drawings of versions 5 and 6', () => {
	/** Numbers that are the same in every run. */
	function random(seed: number): (limit: number) => number {
		let state = seed;
		return (limit) => {
			state = (state * 1103515245 + 12345) & 0x7fffffff;
			return (state >>> 8) % limit;
		};
	}
	it.each([
		['pictures', withMaster(withPage(PICTURES), 7)],
		['links', withPage(adoptChunks(narrowChunks(pagesOf(LINKS.blocks)[2]!.bytes), FIRST_NAME))],
		['version 5', VERSION5],
	])('are read or refused: %s', (_, file) => {
		const stream = visioStream(file);
		const next = random(7);
		for (let run = 0; run < 60; run++) {
			const bytes = stream.slice();
			for (let i = 0; i < 6; i++) bytes[54 + next(bytes.length - 54)] = next(256);
			try {
				const { document } = upgradeVsd(withVisioStream(file, bytes));
				for (const page of document.pages) for (const shape of page.shapes) void shape.kind;
			} catch (error) {
				expect(String(error)).toMatch(/^\w*Error: .*(VSD|OLE2 edit)/);
			}
		}
	}, 60_000);
});
