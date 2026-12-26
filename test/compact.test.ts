import { readFileSync } from 'node:fs';
import { isDeepStrictEqual } from 'node:util';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, CfbDocument, createPpt, createPub, createVsd, createXls, decryptOfficeDocument, listCompoundFile, parsePpt, parsePub, parseVsd, parseXls,
	UnsupportedOle2EditError,
} from '../src/index.js';
import { readPreservedXlsSst } from '../src/legacy-excel-preserved-sst.js';
import { XlsSstEditor } from '../src/legacy-excel-sst-editor.js';
import { ByteWriter, parseXlsStream, rec, serializeXlsStream } from '../src/legacy-excel-stream-model.js';
import { resizeCompoundFileStream } from '../src/ole2-stream-resize.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { vsdBlockData } from '../src/vsd-edit.js';
import { isVsdTable, readVsdDrawing, type VsdBlock } from '../src/vsd-reader.js';
import { appendBytes, editLegacyBlocks, pointerTo, setPointer, visioStream, words } from './helpers/vsd-legacy.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (path: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));
const png = load('doc/objects-input-a.png');
/** Whether any byte of the file, in a stream or not, belongs to a text in 8 or 16 bit characters. */
const holds = (bytes: Uint8Array, text: string): boolean =>
	Buffer.from(bytes).includes(Buffer.from(text, 'latin1')) || Buffer.from(bytes).includes(Buffer.from(text, 'utf16le'));
const holdsPicture = (bytes: Uint8Array): boolean => Buffer.from(bytes).includes(png.subarray(60, 200));
/** The blocks of a drawing are compressed. */
const unpacked = (bytes: Uint8Array): Uint8Array =>
	Uint8Array.from(Buffer.concat([bytes, readVsdDrawing(bytes).stream, ...readVsdDrawing(bytes).blocks.map((block) => block.bytes)]));

/** A file with old bytes in a free sector and behind the end of a stream. */
function withLeftovers(bytes: Uint8Array): Uint8Array {
	const { nodes, options } = listCompoundFile(bytes);
	const data = new Uint8Array(5000);
	data.set(Buffer.from('SecretSlack'), 4800);
	const file = Buffer.from(buildCompoundFile([...nodes, { path: ['Leftover'], data }], options));
	const entry = file.indexOf(Buffer.from('Leftover', 'utf16le'));
	file.writeUInt32LE(4700, entry + 120);
	const free = Buffer.alloc(512);
	free.write('SecretSector', 100);
	return new Uint8Array(Buffer.concat([file, free]));
}
const expectClean = (bytes: Uint8Array): void => {
	expect([holds(bytes, 'SecretSlack'), holds(bytes, 'SecretSector')]).toEqual([false, false]);
	expect(listCompoundFile(bytes, { strict: true }).warnings).toEqual([]);
};

describe('compact', () => {
	it('drops replaced and deleted content of a workbook', () => {
		const document = createXls();
		const [sheet] = document.sheets;
		sheet!.setCells([['SecretCell', 0], ['SecretÜnicode', 1], ['Ωmega SecretWide', 2], ['Keep', 3], ['Keep', 4], ['', 5], ['', 6]].map(([value, row]) => ({ row: Number(row), col: 0, value: value! })));
		sheet!.cell(5, 0)!.setRichText([{ text: 'Secret' }, { text: 'Rich', font: { bold: true } }]);
		sheet!.cell(6, 0)!.setRichText([{ text: 'Public' }, { text: 'Rich', font: { bold: true } }]);
		const picture = sheet!.insertPicture(png, { row: 8, col: 1 });
		sheet!.setComment(3, 0, { text: 'SecretComment' });
		document.addSheet('Other').setCell(0, 0, 'SecretSheet');
		document.documentProperties.setBuiltIn('title', 'SecretTitle'.repeat(40));
		const secrets = ['SecretCell', 'SecretÜnicode', 'Ωmega SecretWide', 'SecretRich', 'SecretComment', 'SecretSheet', 'SecretTitle'];
		const full = document.serialize();
		expect([secrets.filter((text) => !holds(full, text)), holdsPicture(full)]).toEqual([[], true]);

		picture.remove();
		sheet!.removeComment(3, 0);
		sheet!.setCells([0, 1, 2, 5].map((row) => ({ row, col: 0, value: row })));
		document.sheets[1]!.remove();
		document.documentProperties.setBuiltIn('title', 'Public');
		const edited = document.serialize();
		expect(secrets.some((text) => holds(edited, text)) || holdsPicture(edited)).toBe(true);
		const { workbook, revision } = document;
		document.compact();
		expect(document.revision).toBe(revision + 1);
		for (const bytes of [document.serialize(), decryptOfficeDocument(document.serialize({ password: 'pw' }), 'pw')]) {
			expect([secrets.filter((text) => holds(bytes, text)), holdsPicture(bytes)]).toEqual([[], false]);
			checkXlsPointers(bytes);
			const next = parseXls(bytes);
			expect(next.workbook).toEqual(workbook);
			expect(next.documentProperties.builtIn.title).toBe('Public');
		}
		// The numbers of the other strings follow, and later edits build on the smaller table.
		expect(sheet!.cells.filter(({ row }) => row > 2).map(({ value }) => value)).toEqual(['Keep', 'Keep', 5, 'PublicRich']);
		sheet!.setCell(9, 0, 'Later');
		expect(parseXls(document.serialize()).workbook).toEqual(document.workbook);
		document.compact();
		const { revision: last } = document;
		document.compact();
		expect(document.revision).toBe(last);
	});

	it('keeps a protected workbook protected', () => {
		const document = createXls();
		document.sheets[0]!.setCells([{ row: 0, col: 0, value: 'SecretCell' }, { row: 1, col: 0, value: 'Keep' }]);
		const opened = parseXls(document.serialize({ password: 'pw' }), { password: 'pw' });
		opened.sheets[0]!.setCell(0, 0, null);
		expect(holds(decryptOfficeDocument(opened.serialize(), 'pw'), 'SecretCell')).toBe(true);
		opened.compact();
		const saved = opened.serialize();
		expect(() => parseXls(saved)).toThrow();
		expect(holds(saved, 'Keep')).toBe(false);
		expect(holds(decryptOfficeDocument(saved, 'pw'), 'SecretCell')).toBe(false);
		expect(parseXls(saved, { password: 'pw' }).sheets[0]!.cell(1, 0)!.value).toBe('Keep');
	});

	it('writes a string table of several records again', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const text = (row: number): string => `${row % 3 ? 'é' : '日本'}${String(row).repeat(1 + (row % 40))}`;
		sheet.setCells(Array.from({ length: 1500 }, (_, row) => ({ row, col: 0, value: row === 700 ? 'x'.repeat(30000) : text(row) })));
		sheet.setCells(Array.from({ length: 750 }, (_, i) => ({ row: i * 2 + 1, col: 0, value: null })));
		const { workbook } = document;
		document.compact();
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(parseXls(bytes).workbook.sheets[0]!.cells).toEqual(workbook.sheets[0]!.cells);
		const { entries } = readPreservedXlsSst(readCompoundFileStream(bytes, ['Workbook'])!);
		expect(entries).toHaveLength(750);
	});

	it('keeps the phonetic text of strings', () => {
		const document = createXls();
		document.sheets[0]!.setCells([{ row: 0, col: 0, value: 'Gone' }, { row: 1, col: 0, value: 'Kept' }]);
		const stream = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!);
		const phonetic = Uint8Array.from({ length: 9000 }, (_, i) => i % 251);
		const head = new ByteWriter().u32(2).u32(2).u16(4).u8(0).chars('Gone', false).u16(4).u8(4).u32(phonetic.length).chars('Kept', false);
		const room = 8224 - head.length;
		const at = stream.globals.findIndex(({ op }) => op === 0x00fc);
		stream.globals.splice(at, 1, rec(0x00fc, head.bytes(phonetic.subarray(0, room)).done()), rec(0x003c, phonetic.slice(room)));
		// Only the second string is used.
		for (const { records } of stream.substreams) records.splice(0, records.length, ...records.filter(({ op, data }) => op !== 0x00fd || data[0] === 1));
		const editor = new XlsSstEditor(stream);
		editor.compact();
		editor.finish();
		const [entry, ...rest] = readPreservedXlsSst(serializeXlsStream(stream)).entries;
		expect(rest).toEqual([]);
		expect(entry).toMatchObject({ text: 'Kept', extended: phonetic });
	});

	it('drops replaced and deleted content of a drawing', () => {
		const document = createVsd();
		const page = document.pages[0]!;
		const box = { pinX: 2, pinY: 2, width: 1, height: 1 };
		page.addShape({ kind: 'rectangle', ...box, text: 'SecretShape' });
		const kept = page.addShape({ kind: 'rectangle', ...box, text: 'SecretText' });
		const picture = page.addShape({ kind: 'picture', ...box, data: png });
		document.addPage({ name: 'SecretPage' });
		document.addStyle('SecretStyle');
		const secrets = ['SecretShape', 'SecretText', 'SecretPage', 'SecretStyle'];
		const full = unpacked(document.serialize());
		expect([secrets.filter((text) => !holds(full, text)), holdsPicture(full)]).toEqual([[], true]);
		page.shapes[0]!.delete();
		kept.text = 'Public\n';
		picture.delete();
		document.pages[1]!.delete();
		document.deleteStyle(document.styles.find(({ name }) => name === 'SecretStyle')!.id);
		// The names of what was deleted stay in the string table.
		const edited = document.serialize();
		expect(holds(unpacked(edited), 'SecretPage')).toBe(true);
		const { revision } = document;
		document.compact();
		const bytes = document.serialize();
		expect(document.revision).toBe(revision + 1);
		expect(bytes.length).toBeLessThan(edited.length);
		expect([secrets.filter((text) => holds(unpacked(bytes), text)), holdsPicture(bytes)]).toEqual([[], false]);
		expect(document.pages.map(({ name }) => name)).toEqual([page.name]);
		expect(kept.text).toBe('Public\n');
		expect(parseVsd(bytes).pages[0]!.shapes.map(({ text }) => text)).toEqual(document.pages[0]!.shapes.map(({ text }) => text));
	});

	it.each(['native-extras', 'native-rich', 'native-hierarchy', 'native-formulas'])('keeps every name that %s uses', (name) => {
		const source = load(`vsd/${name}.vsd`);
		const document = parseVsd(source);
		document.compact();
		const stream = (bytes: Uint8Array) => readCompoundFileStream(bytes, ['VisioDocument']);
		expect(stream(document.serialize())).toEqual(stream(source));
	});

	it('clears what lies between the blocks of a drawing', () => {
		const source = load('vsd/native-rich.vsd');
		const { nodes, options } = listCompoundFile(source);
		const node = nodes.find(({ path }) => path[0] === 'VisioDocument')!;
		const { blocks } = readVsdDrawing(source);
		const ends = blocks.map(({ offset, length }) => offset + length);
		const gap = ends.find((end) => end + 4 <= node.data!.length && !blocks.some(({ offset }) => offset >= end && offset < end + 4))!;
		const data = new Uint8Array(node.data!);
		data.set(Buffer.from('Old!'), gap);
		const dirty = buildCompoundFile(nodes.map((item) => (item === node ? { ...node, data } : item)), options);
		const document = parseVsd(dirty);
		document.compact();
		expect(readCompoundFileStream(document.serialize(), ['VisioDocument'])).toEqual(node.data);
	});

	/** Everything that a drawing says, whatever the places of its blocks are. */
	const content = (bytes: Uint8Array) => {
		const drawing = readVsdDrawing(bytes, true);
		return {
			blocks: drawing.blocks.map((block) => ({ type: block.type, index: block.index, data: isVsdTable(block.type, block.format) ? undefined : Buffer.from(block.bytes).toString('base64') })),
			pages: drawing.pages,
			masters: drawing.masters,
		};
	};
	/** A drawing with old bytes behind its last block. */
	const withOldBlock = (bytes: Uint8Array): Uint8Array => appendBytes(bytes, new TextEncoder().encode('SecretBlock')).file;

	it.each([
		'vsd-legacy/v5_Connection_Types', 'vsd-legacy/Visio5PlanWithDimensions', 'vsd-legacy/v6-non-utf16le', 'vsd-legacy/Visio6PlanWithDimensions', 'vsd/native-foreign',
	])('drops old bytes of %s and nothing else', (name) => {
		const dirty = withLeftovers(withOldBlock(load(`${name}.vsd`)));
		expect(holds(visioStream(dirty), 'SecretBlock')).toBe(true);
		const document = parseVsd(dirty);
		document.compact();
		const clean = document.serialize();
		expectClean(clean);
		expect(holds(visioStream(clean), 'SecretBlock')).toBe(false);
		expect(isDeepStrictEqual(content(clean), content(dirty))).toBe(true);
		expect(document.version).toBe(readVsdDrawing(dirty, true).version);
		document.compact();
		expect(Buffer.compare(document.serialize(), clean)).toBe(0);
	});

	/** Path of a block as the helpers name it. */
	const pathOf = (block: VsdBlock): string => (block.parent ? `${pathOf(block.parent)}/${block.type.toString(16)}#${block.index}` : '14');
	/** A drawing with two lists of used strings, whose second pointer leads somewhere else. */
	const redirected = (change: (first: VsdBlock, size: number) => { offset: number; length: number; type?: number; format?: number }): Uint8Array => {
		const source = createVsd({ pages: [{ name: 'One' }, { name: 'Two' }] });
		source.pages[1]!.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1, text: 'Kept' });
		const bytes = withOldBlock(source.serialize());
		const lists = readVsdDrawing(bytes).blocks.filter(({ type, parent }) => type === 0x0b && parent?.parent?.parent?.type === 0x27);
		const [first, second] = [lists[0]!, lists.at(-2)!];
		const { type = first.type, format = first.format, offset, length } = change(first, visioStream(bytes).length);
		return setPointer(bytes, pathOf(second.parent!), second.index, pointerTo(type, offset, length, format));
	};

	it.each([
		['the same place', ({ offset, length }: VsdBlock) => ({ offset, length }), false],
		['a part of another block', ({ offset, length }: VsdBlock) => ({ offset: offset + 4, length: length - 4 }), false],
		['more bytes at the same place', ({ offset, length }: VsdBlock) => ({ offset, length: length + 4 }), false],
		['old bytes too', (_: VsdBlock, size: number) => ({ offset: size - 11, length: 11 }), true],
	] as const)('keeps what blocks share when one of them has %s', (_, change, secret) => {
		const shared = redirected(change);
		expect(readVsdDrawing(shared).writable).toBe(secret);
		const document = parseVsd(shared);
		if (!secret) expect(() => { document.pages[1]!.shapes[0]!.text = `${'x'.repeat(50)}\n`; }).toThrow('shared-or-overlapping-allocation');
		document.compact();
		const clean = document.serialize();
		expect(holds(visioStream(clean), 'SecretBlock')).toBe(secret);
		expect(content(clean)).toEqual(content(shared));
		const at = readVsdDrawing(shared).stream.length;
		expect(readVsdDrawing(clean).stream.length).toBe(at);
		expect(document.pages[1]!.shapes.map(({ text }) => text)).toEqual(['Kept\n']);
	});

	it('copies what blocks share where one of them has to change', () => {
		const table = redirected(({ parent }) => ({ offset: parent!.offset, length: parent!.length, type: 0x40, format: parent!.format }));
		// Two pointers that do not agree on what they lead to.
		const lists = redirected(({ parent }) => ({ offset: parent!.offset, length: parent!.length, type: 0x3d, format: parent!.format | 1 }));
		const shared = redirected(({ offset, length }) => ({ offset, length }));
		const page = pagesTable(shared);
		const nameless = editLegacyBlocks(shared, ({ path, data }) => (path === page ? data.slice(0, 4).fill(0) : undefined));
		const names = (bytes: Uint8Array) => readVsdDrawing(bytes).blocks.filter(({ type, parent }) => type === 0x33 && parent?.type === 0x32).map((block) => new TextDecoder('utf-16le').decode(vsdBlockData(block).subarray(4)));
		expect(names(nameless)).toContain('Two\0');
		for (const [name, file] of Object.entries({ table, lists, nameless })) {
			expect(readVsdDrawing(file).writable, name).toBe(false);
			const document = parseVsd(file);
			document.compact();
			const clean = document.serialize();
			expect(holds(visioStream(clean), 'SecretBlock'), name).toBe(false);
			expect(document.pages[1]!.shapes.map(({ text }) => text), name).toEqual(['Kept\n']);
			if (name === 'lists') expect(readVsdDrawing(clean).writable).toBe(true);
			if (name !== 'nameless') continue;
			expect(readVsdDrawing(clean).writable).toBe(true);
			expect(names(clean)).not.toContain('Two\0');
			// Each page has its own list now, with what both had before.
			const used = (bytes: Uint8Array) => readVsdDrawing(bytes).blocks.filter(({ type, parent }) => type === 0x0b && parent?.parent?.parent?.type === 0x27).map((block) => [block.offset, Buffer.from(vsdBlockData(block)).toString('hex')] as const);
			expect(used(clean).length).toBe(used(shared).length + 1);
			document.pages[1]!.shapes[0]!.text = `${'x'.repeat(50)}\n`;
			document.compact();
			expect(parseVsd(document.serialize()).pages.map(({ shapes }) => shapes.map(({ text }) => text))).toEqual([[], [`${'x'.repeat(50)}\n`]]);
		}
	});
	const pagesTable = (bytes: Uint8Array): string => pathOf(readVsdDrawing(bytes).blocks.find(({ type, parent }) => type === 0xc9 && parent?.type === 0x27)!);

	it('refuses to clear what a block of an unknown kind points to', () => {
		for (const name of ['vsd/native-foreign', 'vsd-legacy/v6-non-utf16le', 'vsd-legacy/v5_Connection_Types']) {
			const first = appendBytes(load(`${name}.vsd`), new TextEncoder().encode('SecretBlock'));
			const narrow = name.includes('v5');
			const pointer = narrow ? Uint8Array.from([0x3e, 0, 0x40, 0, 0, 0, 0, 0, ...words(first.offset, 11)]) : pointerTo(0x3e, first.offset, 11, 0x40);
			// The colours end with bytes that nothing reads.
			const path = pathOf(readVsdDrawing(first.file, true).blocks.find(({ type }) => type === 0x16)!);
			const file = editLegacyBlocks(first.file, (block) => (block.path === path ? Uint8Array.from([...block.data, ...pointer]) : undefined));
			expect(() => parseVsd(file).compact(), name).toThrow('unresolved-pointer');
			// On request the bytes stay, and everything else goes.
			const more = appendBytes(file, new TextEncoder().encode('OtherSecret')).file;
			const document = parseVsd(more);
			document.compact({ keepUnknown: true });
			const kept = visioStream(document.serialize());
			expect([holds(kept, 'SecretBlock'), holds(kept, 'OtherSecret')], name).toEqual([true, false]);
			expect(isDeepStrictEqual(content(document.serialize()), content(more)), name).toBe(true);
		}
	});

	it.each(['native-rich', 'native-foreign'])('follows tables in %s whose format does not say that they are tables', (name) => {
		const source = load(`vsd/${name}.vsd`);
		// Visio itself stores some lists of used strings this way.
		const plain = readVsdDrawing(source).blocks.filter(({ type }) => type === 0x40).reduce((bytes, block) => {
			const now = readVsdDrawing(bytes).blocks.find((item) => item.type === 0x40 && pathOf(item) === pathOf(block))!;
			return setPointer(bytes, pathOf(now.parent!), now.index, pointerTo(0x40, now.offset, now.length, 2));
		}, source);
		const lists = (bytes: Uint8Array) => readVsdDrawing(bytes).blocks.filter(({ type }) => type === 0x0b).map((block) => [pathOf(block), Buffer.from(vsdBlockData(block)).toString('hex')]);
		expect(lists(plain)).toEqual(lists(source));
		const document = parseVsd(plain);
		document.compact();
		expect(lists(document.serialize())).toEqual(lists(source));
		// An edit moves the blocks, and the pointers to the lists with them.
		const shape = document.pages[0]!.shapes.find(({ kind }) => kind === 'foreign' || kind === 'shape')!;
		shape.setUserRow('Longer', { value: 1 });
		document.addPage({ name: 'More' });
		const { blocks } = readVsdDrawing(document.serialize());
		const kept = readVsdDrawing(source).blocks.filter(({ type, parent }) => type === 0x40 && parent?.type === 0x3f).length;
		expect(blocks.filter(({ type, format }) => type === 0x40 && format === 2).length).toBe(kept);
		expect(blocks.filter(({ type, parent }) => type === 0x0b && parent?.format === 2).length).toBe(kept * 2);
	});

	it('drops replaced and deleted content of a publication', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const frame = { x: 20, y: 20, width: 100, height: 60 };
		const box = page.addTextBox(frame, 'SecretBox'), kept = page.addTextBox({ ...frame, y: 200 }, 'SecretText');
		const picture = page.addPicture(png, { ...frame, y: 400 });
		const full = document.serialize();
		expect([holds(full, 'SecretBox'), holds(full, 'SecretText'), holdsPicture(full)]).toEqual([true, true, true]);
		box.delete();
		picture.delete();
		kept.text!.text = 'Public';
		document.compact();
		const bytes = document.serialize();
		expect([holds(bytes, 'SecretBox'), holds(bytes, 'SecretText'), holdsPicture(bytes)]).toEqual([false, false, false]);
		expect(parsePub(bytes).stories.map(({ text }) => text)).toEqual(document.stories.map(({ text }) => text));
		expect(kept.text!.text).toContain('Public');
	});

	it('drops a deleted picture from a small picture stream of a presentation', () => {
		const source = createPpt();
		const bounds = { x: 0, y: 0, width: 100, height: 100 };
		const slide = source.slides[0] ?? source.addSlide();
		slide.addPicture({ data: png, bounds, name: 'Gone' });
		slide.addPicture({ data: load('doc/objects-input-b.jpg'), bounds, name: 'Kept' });
		const bytes = source.serialize();
		const pictures = readCompoundFileStream(bytes, ['Pictures'])!;
		expect(pictures.length).toBeLessThanOrEqual(4096);
		// PowerPoint fills the stream up to 4096 bytes.
		const padded = resizeCompoundFileStream(bytes, ['Pictures'], Uint8Array.from({ length: 4096 }, (_, i) => pictures[i] ?? 0));
		const document = parsePpt(padded.bytes);
		document.slides[0]!.shapes.find(({ name }) => name === 'Gone')!.delete();
		expect(holdsPicture(document.serialize())).toBe(true);
		document.compact();
		expect(holdsPicture(document.serialize())).toBe(false);
		expect(readCompoundFileStream(document.serialize(), ['Pictures'])).toHaveLength(4096);
		// The entry of the deleted picture stays empty, so that the other one keeps its number.
		const stored = () => parsePpt(document.serialize()).pictures.map(({ image }) => image && new Uint8Array(image.data));
		expect(stored()).toEqual([undefined, load('doc/objects-input-b.jpg')]);
		// Later pictures take the free room again.
		document.slides[0]!.addPicture({ data: png, bounds, name: 'New' });
		expect(stored()).toEqual([undefined, load('doc/objects-input-b.jpg'), png]);
	});

	it.each([
		['compound file', () => new CfbDocument(withLeftovers(createXls().serialize()))],
		['workbook', () => parseXls(withLeftovers(createXls().serialize()))],
		['Excel 5.0/95 workbook', () => parseXls(withLeftovers(load('xls/workbook-biff5.xls')))],
		['drawing', () => parseVsd(withLeftovers(createVsd().serialize()))],
		['publication', () => parsePub(withLeftovers(createPub().serialize()))],
	] as const)('leaves no old bytes in free sectors and behind streams of a %s', (_, open) => {
		const document = open();
		const before = document.serialize();
		expect([holds(before, 'SecretSlack'), holds(before, 'SecretSector')]).toEqual([true, true]);
		const streams = (bytes: Uint8Array) => listCompoundFile(bytes).nodes.map(({ path, data }) => [path, data?.length]);
		document.compact();
		expectClean(document.serialize());
		expect(document.dirty).toBe(true);
		if (document.kind !== 'pub') expect(streams(document.serialize())).toEqual(streams(before));
	});

	it('keeps a storage whose name has a letter without a capital', () => {
		const document = new CfbDocument(buildCompoundFile([{ path: ['Größe', 'µ'], data: new Uint8Array([1]) }, { path: ['GROSSE'], data: new Uint8Array([2]) }]));
		document.compact();
		const saved = document.serialize();
		expect([...readCompoundFileStream(saved, ['GRÖßE', 'µ'])!]).toEqual([1]);
		expect([...readCompoundFileStream(saved, ['grosse'])!]).toEqual([2]);
	});

	it('leaves handles of a compound file usable', () => {
		const document = new CfbDocument(createXls().serialize());
		const stream = document.createStream(['Notes'], new Uint8Array(6000).fill(65));
		stream.bytes = new Uint8Array(20).fill(66);
		expect(holds(document.serialize(), 'A'.repeat(100))).toBe(true);
		document.compact();
		expect(holds(document.serialize(), 'A'.repeat(100))).toBe(false);
		expect(stream.bytes).toEqual(new Uint8Array(20).fill(66));
	});

	it('changes nothing when it is refused', () => {
		const { nodes, options } = listCompoundFile(createXls().serialize());
		const { data } = nodes.find(({ path }) => path[0] === 'Workbook')!;
		// A record of an unknown kind may hold positions in the stream.
		const eof = data!.length - 4;
		const odd = Uint8Array.from([...data!.subarray(0, eof), 0xef, 0xbe, 2, 0, 1, 2, ...data!.subarray(eof)]);
		const document = parseXls(buildCompoundFile(nodes.map((node) => (node.data === data ? { ...node, data: odd } : node)), options));
		const before = document.serialize();
		expect(() => document.compact()).toThrow(UnsupportedOle2EditError);
		expect([document.serialize(), document.dirty]).toEqual([before, false]);
	});
});
