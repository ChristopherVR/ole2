import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { convertPivotSource, convertPivotView } from '../src/legacy-excel-biff5-pivots.js';
import { ByteWriter, rec, viewOf, type XlsRec } from '../src/legacy-excel-stream-model.js';
import { parseXls } from '../src/ole2-document.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const fixture = (name = 'parts'): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-biff5-${name}.xls`, import.meta.url)));

function records(stream: Uint8Array): XlsRec[] {
	const view = viewOf(stream);
	const out: XlsRec[] = [];
	for (let at = 0; at + 4 <= stream.length; ) {
		const size = view.getUint16(at + 2, true);
		out.push({ op: view.getUint16(at, true), data: stream.slice(at + 4, at + 4 + size) });
		at += 4 + size;
	}
	return out;
}

/** The file with records added before the window settings of its last sheet, which no position points past. */
function withRecords(file: Uint8Array, added: readonly XlsRec[]): Uint8Array {
	const { nodes, options } = listCompoundFile(file);
	const book = nodes.find(({ path }) => path[0] === 'Book')!;
	const all = records(book.data!);
	all.splice(all.findLastIndex(({ op }) => op === 0x023e), 0, ...added);
	const out = new ByteWriter();
	for (const { op, data } of all) out.u16(op).u16(data.length).bytes(data);
	return buildCompoundFile(nodes.map((node) => (node === book ? { ...node, data: out.done() } : node)), options);
}

/** A list box over A1:A6 as Excel 5.0/95 stores it. Excel 16 crashes when it writes one, but opens it. */
function listBox(id: number, style: number, chosen: readonly number[]): XlsRec {
	const range = [7, 0, 0, 0, 0, 0, 0x25, 0, 0, 5, 0, 0, 0, 0];
	return rec(
		0x005d,
		new ByteWriter()
			.bytes(Uint8Array.of(1, 0, 0, 0, 0x12, 0, id, 0, 0x14, 0x06))
			.bytes(Uint8Array.of(2, 0, 0x55, 0, 0, 0, 0xb1, 0, 4, 0, 0xab, 0, 5, 0, 0xe6, 0))
			.bytes(new Uint8Array(8))
			.bytes(Uint8Array.of(0x41, 0x41, 1, 1, 0x40, 0, 1, 1, 0, 0))
			.bytes(Uint8Array.of(0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 7, 0, 0, 0, 0x10, 0, 1, 0))
			.bytes(new Uint8Array(24))
			.u32(0)
			.u16(range.length)
			.bytes(Uint8Array.from(range))
			.u16(6)
			.u16(0)
			.u16(style)
			.u16(0)
			.bytes(Uint8Array.from(chosen))
			.done(),
	);
}

describe('embedded files and settings of Excel 5.0/95 workbooks', () => {
	it('keeps embedded and linked files and pictures of cells', () => {
		const document = parseXls(fixture());
		expect(document.upgradeToBiff8()).toEqual([]);
		const saved = document.serialize();
		checkXlsPointers(saved);
		const objects = parseXls(saved).sheets[0]!.oleObjects;
		expect(objects.map(({ kind, snapshot }) => [kind, snapshot.progId, snapshot.name])).toEqual([
			['embedded', 'Excel.Sheet.8', 'File'],
			['linked', 'Excel.Sheet.8', 'Link'],
			['linked', 'Word.Document.12', 'Object 3'],
			['camera', undefined, 'Camera'],
		]);
		expect(objects.map(({ path }) => path)).toEqual([undefined, 'C:\\data\\Prices.xls', 'C:\\data\\Notes.docx', undefined]);
		expect(objects[2]!.snapshot.autoUpdate).toBe(true);
		expect(objects[3]!.snapshot.formula).toBe('One!$A$1:$B$3');
		const inner = parseXls(objects[0]!.file!.data);
		expect(inner.workbook.sheets[0]!.cells[0]!.value).toBe('embedded');
		const names = listCompoundFile(saved).nodes.filter(({ path }) => path.length === 1).map(({ path }) => path[0]);
		expect(names).toEqual(expect.arrayContaining(['MBD00010001', 'LNK00010001', 'LNK00010002']));
	});

	it('lets the objects be changed afterwards', () => {
		const document = parseXls(fixture());
		document.upgradeToBiff8();
		const [file, link] = document.sheets[0]!.oleObjects;
		link!.replace({ path: 'C:\\data\\Other.xls' });
		file!.remove();
		const left = parseXls(document.serialize()).sheets[0]!.oleObjects;
		expect(left.map(({ path }) => path)).toEqual(['C:\\data\\Other.xls', 'C:\\data\\Notes.docx', undefined]);
	});

	it('keeps consolidation and sort settings', () => {
		const document = parseXls(fixture());
		document.upgradeToBiff8();
		const stream = listCompoundFile(document.serialize()).nodes.find(({ path }) => path[0] === 'Workbook')!.data!;
		const found = records(stream).filter(({ op }) => [0x0050, 0x0051, 0x0052, 0x0090].includes(op));
		const hex = found.map(({ op, data }) => [op, Buffer.from(data).toString('latin1')]);
		expect(hex).toEqual([
			[0x0050, '\x08\0\x01\0\x01\0\0\0'],
			[0x0051, `\0\0\x02\0\0\x01\x04\0\x01\x02\0O\0n\0e\0`],
			[0x0052, `\x04\0\x01A\0r\0e\0a\0\0\0`],
			[0x0090, expect.stringContaining('C\0o\0l\0u\0m\0n\0 \0B\0')],
		]);
	});

	it('keeps the lines that are selected in a list', () => {
		const document = parseXls(withRecords(fixture(), [listBox(1, 0x18, [0, 1, 0, 1, 1, 0]), listBox(2, 0x28, [1, 0, 0, 0, 0, 1])]));
		expect(document.upgradeToBiff8()).toEqual([]);
		const lists = document.sheets.at(-1)!.controls.map(({ snapshot }) => snapshot);
		expect(lists).toMatchObject([
			{ kind: 'listBox', listRange: '$A$1:$A$6', selected: [2, 4, 5] },
			{ kind: 'listBox', listRange: '$A$1:$A$6', selected: [1, 6] },
		]);
	});

	it('reports a list without its lines and an object without its data', () => {
		const short = parseXls(withRecords(fixture(), [listBox(1, 0x18, [0, 1])]));
		expect(short.upgradeToBiff8()).toEqual(['drawings']);
		const { nodes, options } = listCompoundFile(fixture());
		const extra = parseXls(buildCompoundFile([...nodes, { path: ['MBD000000FF'] }], options));
		expect(extra.upgradeToBiff8()).toEqual(['embedded objects']);
	});

	it('converts the query of a pivot table', () => {
		const decode = (bytes: Uint8Array): string => new TextDecoder('windows-1252').decode(bytes);
		const text = (value: string): XlsRec => rec(0x00cd, new ByteWriter().u16(value.length).chars(value, false).done());
		const source = convertPivotSource(
			[rec(0x00d5, [1, 0]), rec(0x00e3, [2, 0]), rec(0x00dc, [0xff, 0xff, 0, 0, 1, 0]), text('SELECT * FROM a'), text(`DSN=${'x'.repeat(200)}`)],
			decode,
		);
		expect(source.slice(2, 6).map(({ op, data }) => [op, data.length])).toEqual([
			[0x00dc, 12],
			[0x00cd, 33],
			[0x00cd, 257],
			[0x00cd, 157],
		]);
		expect([...source[2]!.data]).toEqual([0x19, 0, 0, 0, 1, 0, 0, 0, 0, 0, 2, 0]);
		const table = records(listCompoundFile(fixture('objects')).nodes.find(({ path }) => path[0] === 'Book')!.data!);
		const start = table.findIndex(({ op }) => op === 0x00b0);
		const own = table.slice(start, table.findIndex(({ op }, i) => i > start && op === 0x023e)).filter(({ op }) => [0x00b0, 0x00b1, 0x00b2, 0x00b4, 0x00b5, 0x00b6, 0x00c5].includes(op));
		expect(convertPivotView(own, decode, true).map(({ op }) => op)).toEqual(expect.arrayContaining([0x0802, 0x0803]));
		expect(convertPivotView(own, decode).map(({ op }) => op)).not.toContain(0x0803);
	});
});

describe('shapes in charts of Excel 5.0/95', () => {
	it('keeps their kind, place, text and pictures, on a sheet and in a chart sheet', () => {
		const document = parseXls(fixture('chart-shapes'));
		expect(document.upgradeToBiff8()).toEqual([]);
		checkXlsPointers(document.serialize());
		// The points at which Excel 16 shows the shapes of the BIFF5 file, less what its screen rounds.
		const places: Record<string, number[]> = { Pair: [40, 30, 220, 60], Arrow: [100, 150, 200, 100], Note: [250, 200, 100, 40], Dots: [300, 100, 9, 9], Corner: [150, 60, 30, 30] };
		for (const kind of ['chart', 'worksheet']) {
			const chart = document.sheets.find((sheet) => sheet.kind === kind)!.charts[0]!;
			expect(chart.unsupported).toEqual([]);
			expect(chart.shapes.map(({ name }) => name)).toEqual(['Pair', 'Box', 'Oval', 'Arrow', 'Note', 'Corner']);
			expect(chart.shapes.find(({ name }) => name === 'Note')).toMatchObject({ kind: 'textBox', text: 'Text in a chart' });
			expect(chart.pictures).toMatchObject([{ name: 'Dots', format: 'bmp' }]);
			for (const [name, values] of Object.entries(places)) {
				const { bounds } = [...chart.shapes, ...chart.pictures].find((shape) => shape.name === name)!;
				[bounds!.left, bounds!.top, bounds!.width, bounds!.height].forEach((value, i) => expect(Math.abs(value - values[i]!), `${kind} ${name}`).toBeLessThan(2.2));
			}
		}
	});

	it('keeps a shape whose name has a wrong size without the name, as Excel does, and leaves out other damaged objects', () => {
		const damage = (type: number, change: (data: Uint8Array) => void): string[] => {
			const { nodes, options } = listCompoundFile(fixture('objects'));
			const book = nodes.find(({ path }) => path[0] === 'Book')!;
			const all = records(book.data!);
			const hit = all.find(({ op, data }) => op === 0x005d && viewOf(data).getUint16(4, true) === type)!;
			change(hit.data);
			const out = new ByteWriter();
			for (const { op, data } of all) out.u16(op).u16(data.length).bytes(data);
			book.data = out.done();
			const document = parseXls(buildCompoundFile(nodes, options));
			const before = document.upgradeToBiff8();
			checkXlsPointers(document.serialize());
			return [String(document.sheets.flatMap(({ shapes }) => shapes).length), ...before];
		};
		const [count, ...lost] = damage(2, () => {});
		// Field with the size of the name, and the size before the name itself.
		for (const at of [30, 44]) expect(damage(2, (data) => (data[at] = 0xff))).toEqual([count, ...lost]);
		// Excel 16 does not open a file with an unknown type of object.
		expect(damage(2, (data) => (data[4] = 99))).toEqual([String(Number(count) - 1), ...lost, 'drawings']);
	});
});
