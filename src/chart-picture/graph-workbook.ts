/**
 * Microsoft Graph charts ([MS-OGRAPH]) as Excel workbooks and back. Both
 * formats describe a chart with the same records; Graph keeps the numbers in a
 * datasheet of its own and points at whole rows or columns of it.
 *
 * @module chart-picture/graph-workbook
 */

import { ByteWriter, needsWide, parseXlsStream, rec, serializeXlsStream, viewOf, type XlsRec } from '../legacy-excel-stream-model.js';
import type { XlsCellValue } from '../legacy-excel-workbook-types.js';
import { buildCompoundFile } from '../ole2-tree-write.js';
import { createXls } from '../xls-create.js';
import { XlsDocument, type XlsCellInput } from '../xls-document.js';
import { readCompoundFileStream } from '../ole2-stream-edit.js';
import { keepDatasheet, shownLines } from './graph-datasheet.js';
import { cellName, parseReference, refuse } from './references.js';

const OP = {
	bof: 0x0809,
	eof: 0x000a,
	label: 0x0004,
	number: 0x0003,
	font: 0x0031,
	fontX: 0x1026,
	boundSheet: 0x0085,
	palette: 0x0092,
	dimensions: 0x0200,
	format: 0x041e,
	style: 0x0293,
	units: 0x1001,
	chart: 0x1002,
	series: 0x1003,
	begin: 0x1033,
	end: 0x1034,
	seriesText: 0x100d,
	seriesParent: 0x104a,
	reference: 0x1051,
	datasheet: 0x1052,
	excludeRows: 0x1053,
	excludeColumns: 0x1054,
	orient: 0x1055,
	extensions: 0x0850,
	labelContents: 0x086b,
} as const;
const MAX_CELLS = 100000;
export const DATASHEET = 'Datasheet';
const CHART_SHEET = 'Chart';

interface GraphStream {
	globals: XlsRec[];
	/** Records before `Units`, without the datasheet. */
	head: XlsRec[];
	datasheet: XlsRec[];
	/** `Units` and the `Chart` block. */
	body: XlsRec[];
	tail: XlsRec[];
}

function split(stream: Uint8Array): GraphStream {
	const records: XlsRec[] = [];
	const view = viewOf(stream);
	for (let at = 0; at + 4 <= stream.length; ) {
		const op = view.getUint16(at, true);
		const size = view.getUint16(at + 2, true);
		if (at + 4 + size > stream.length || records.length > 1e6) refuse('Graph chart is damaged');
		records.push(rec(op, stream.slice(at + 4, at + 4 + size)));
		at += 4 + size;
	}
	const second = records.findIndex((item, i) => i > 0 && item.op === OP.bof);
	if (records[0]?.op !== OP.bof || second < 0) refuse('Graph chart is damaged');
	const sheet = records.slice(second);
	const units = sheet.findIndex((item) => item.op === OP.units);
	const chart = sheet.findIndex((item) => item.op === OP.chart);
	const data = sheet.findIndex((item) => item.op === OP.datasheet);
	const dataEnd = sheet.findIndex((item, i) => i > data && item.op === OP.end);
	const end = blockEnd(sheet, chart);
	if (units < 0 || chart < units || data < 0 || dataEnd < 0 || dataEnd > units || end < 0) refuse('Graph chart is damaged');
	return {
		globals: records.slice(0, second),
		head: [...sheet.slice(0, data), ...sheet.slice(dataEnd + 1, units)],
		datasheet: sheet.slice(data, dataEnd + 1),
		body: sheet.slice(units, end + 1),
		tail: sheet.slice(end + 1),
	};
}
/** Index of the `End` that closes the block after the record at `index`. */
function blockEnd(records: readonly XlsRec[], index: number): number {
	let depth = 0;
	for (let i = index + 1; index >= 0 && i < records.length; i++) {
		if (records[i]!.op === OP.begin) depth++;
		else if (records[i]!.op === OP.end && --depth === 0) return i;
		if (!depth) return -1;
	}
	return -1;
}
const join = (records: readonly XlsRec[]): Uint8Array => {
	const w = new ByteWriter();
	for (const { op, data } of records) w.u16(op).u16(data.length).bytes(data);
	return w.done();
};

interface Cell {
	row: number;
	col: number;
	format: number;
	value: string | number;
}
function readCells(datasheet: readonly XlsRec[]): Cell[] {
	const cells: Cell[] = [];
	for (const { op, data } of datasheet) {
		if (data.length < 8 || (op !== OP.label && op !== OP.number)) continue;
		if (cells.length >= MAX_CELLS) refuse('Graph chart has too many cells');
		const view = viewOf(data);
		const place = { row: view.getUint16(0, true), col: view.getUint16(2, true), format: view.getUint16(5, true) };
		if (place.row > 3999 || place.col > 255) continue;
		if (op === OP.number) {
			if (data.length >= 15) cells.push({ ...place, value: view.getFloat64(7, true) });
			continue;
		}
		const wide = (data[8]! & 1) !== 0;
		const count = Math.min(data[7]!, Math.floor((data.length - 9) / (wide ? 2 : 1)));
		cells.push({ ...place, value: Array.from({ length: count }, (_, i) => String.fromCharCode(wide ? view.getUint16(9 + i * 2, true) : data[9 + i]!)).join('') });
	}
	return cells;
}
function writeCell({ row, col, format, value }: Cell): XlsRec {
	const w = new ByteWriter().u16(row).u16(col).u8(0).u16(format);
	if (typeof value === 'number') return rec(OP.number, w.f64(value).done());
	const text = value.slice(0, 255);
	const wide = needsWide(text);
	return rec(OP.label, w.u8(text.length).u8(wide ? 1 : 0).chars(text, wide).done());
}
const formatCodes = (records: readonly XlsRec[]): Map<number, string> => {
	const codes = new Map<number, string>();
	for (const { op, data } of records) {
		if (op !== OP.format || data.length < 5) continue;
		const view = viewOf(data);
		const wide = (data[4]! & 1) !== 0;
		const count = Math.min(view.getUint16(2, true), Math.floor((data.length - 5) / (wide ? 2 : 1)));
		codes.set(view.getUint16(0, true), Array.from({ length: count }, (_, i) => String.fromCharCode(wide ? view.getUint16(5 + i * 2, true) : data[5 + i]!)).join(''));
	}
	return codes;
};
const inRows = (datasheet: readonly XlsRec[]): boolean => datasheet.find((item) => item.op === OP.orient)?.data[0] !== 0;

/** Series blocks of a chart, without trend lines and error bars, which are series too. */
function* seriesBlocks(body: readonly XlsRec[]): Generator<{ from: number; to: number; parts: { index: number; id: number }[] }> {
	for (let i = 0; i < body.length; i++) {
		if (body[i]!.op !== OP.series) continue;
		const to = blockEnd(body, i);
		if (to < 0) return;
		const parts: { index: number; id: number }[] = [];
		let depth = 0;
		let own = true;
		for (let at = i + 1; at < to; at++) {
			const { op, data } = body[at]!;
			if (op === OP.begin) depth++;
			else if (op === OP.end) depth--;
			else if (depth === 1 && op === OP.seriesParent) own = false;
			else if (depth === 1 && op === OP.reference && data.length >= 8) parts.push({ index: at, id: data[0]! });
		}
		if (own) yield { from: i, to, parts };
		i = to;
	}
}

/** An Excel workbook with the datasheet and the chart of a Graph object. */
export function graphToWorkbook(stream: Uint8Array): XlsDocument {
	const graph = split(stream);
	const cells = readCells(graph.datasheet);
	const draft = createXls({ sheets: [DATASHEET] });
	const codes = formatCodes(graph.globals);
	const styles = new Map<number, number>();
	const inputs: XlsCellInput[] = cells.map(({ row, col, value }) => ({ row, col, value }));
	if (inputs.length) draft.sheets[0]!.setCells(inputs);
	cells.forEach((cell, i) => {
		const code = codes.get(cell.format);
		if (!cell.format || code === undefined) return;
		let xf = styles.get(cell.format);
		if (xf === undefined) {
			const target = draft.sheets[0]!.cell(cell.row, cell.col);
			target.setStyle({ numFmt: code });
			xf = target.xf;
			styles.set(cell.format, xf);
		}
		inputs[i] = { ...inputs[i]!, xf };
	});
	if (styles.size) draft.sheets[0]!.setCells(inputs);
	draft.addChartSheet(CHART_SHEET, { type: 'column', series: [{ values: `${DATASHEET}!$B$2` }] }, 0);

	const model = parseXlsStream(readCompoundFileStream(draft.serialize(), ['Workbook'])!);
	const chart = model.substreams.find((item) => item.kind === 0x20)!;
	const units = chart.records.findIndex((item) => item.op === OP.units);
	const end = blockEnd(chart.records, chart.records.findIndex((item) => item.op === OP.chart));
	const body = graph.body.map(({ op, data }) => {
		const copy = data.slice();
		// Excel states the length of a formula where Graph names a row or column.
		if (op === OP.reference && copy.length >= 8) copy.set([0, 0], 6);
		// Graph counts its first four fonts from 0, Excel counts all from 1; both agree from the fifth on.
		if (op === OP.fontX && copy.length >= 2 && viewOf(copy).getUint16(0, true) < 4) copy[0]!++;
		return rec(op, copy);
	});
	// Points stored with the placeholder chart belong to its series.
	const rest = chart.records.slice(end + 1).filter((item) => item.op < 0x0201 || item.op > 0x0205);
	chart.records = [...chart.records.slice(0, units), ...body, ...rest];
	const fonts = graph.globals.filter((item) => item.op === OP.font);
	while (fonts.length && fonts.length < 4) fonts.push(rec(OP.font, fonts[0]!.data.slice()));
	if (fonts.length) swap(model.globals, OP.font, fonts);
	const palette = graph.head.filter((item) => item.op === OP.palette);
	if (palette.length) {
		const at = lastOf(model.globals, OP.style);
		model.globals = model.globals.filter((item) => item.op !== OP.palette);
		model.globals.splice(at + 1, 0, ...palette.map((item) => rec(item.op, item.data.slice())));
	}
	const known = formatCodes(model.globals);
	const added = [...codes].filter(([id]) => !known.has(id));
	const last = lastOf(model.globals, OP.format);
	const formats = graph.globals.filter((item) => item.op === OP.format && added.some(([id]) => id === viewOf(item.data).getUint16(0, true)));
	model.globals.splice(last + 1, 0, ...formats);

	const workbook = new XlsDocument(buildCompoundFile([{ path: ['Workbook'], data: serializeXlsStream(model) }]));
	const node = workbook.sheets[0]!.charts[0];
	if (!node) refuse('Graph chart uses a chart type that cannot be decoded');
	const rows = inRows(graph.datasheet);
	const extent = cells.reduce((most, cell) => Math.max(most, rows ? cell.col : cell.row), 1);
	const line = (index: number): string => {
		const [a, b] = rows ? [cellName(index, 1), cellName(index, extent)] : [cellName(1, index), cellName(extent, index)];
		return `${DATASHEET}!${a}:${b}`;
	};
	const blocks = [...seriesBlocks(graph.body)];
	const { groups } = node;
	node.series.forEach(({ group }, i) => {
		const rowOf = (id: number): number | undefined => {
			const part = blocks[i]?.parts.find((item) => item.id === id);
			const data = part && graph.body[part.index]!.data;
			return data && data[1] ? viewOf(data).getUint16(6, true) : undefined;
		};
		const values = rowOf(1);
		if (values === undefined) return;
		const name = rowOf(0);
		const categories = rowOf(2);
		const sizes = groups[group]!.type === 'bubble' ? rowOf(3) : undefined;
		const label = name === undefined ? undefined : `${DATASHEET}!${rows ? cellName(name, 0) : cellName(0, name)}`;
		node.setSeries(i, {
			values: line(values),
			...(label ? { name: { formula: label } } : {}),
			...(categories === undefined ? {} : { categories: line(categories) }),
			...(sizes === undefined ? {} : { bubbleSizes: line(sizes) }),
		});
	});
	const document = new XlsDocument(workbook.serialize());
	const { height, width } = extentOf(graph);
	const data = (op: number): Uint8Array | undefined => graph.datasheet.find((item) => item.op === op)?.data;
	keepDatasheet(document, { inRows: rows, row: shownLines(data(OP.excludeRows), height), col: shownLines(data(OP.excludeColumns), width) });
	return document;
}

/** Rows and columns of the datasheet up to the last cell, or the last one with a series. */
function extentOf(graph: GraphStream): { height: number; width: number } {
	const cells = readCells(graph.datasheet);
	const extent = { height: Math.max(0, ...cells.map((cell) => cell.row + 1)), width: Math.max(0, ...cells.map((cell) => cell.col + 1)) };
	const across = inRows(graph.datasheet) ? 'height' : 'width';
	for (const { parts } of seriesBlocks(graph.body))
		for (const { index } of parts) {
			const { data } = graph.body[index]!;
			if (data[1]) extent[across] = Math.max(extent[across], viewOf(data).getUint16(6, true) + 1);
		}
	return extent;
}

const lastOf = (records: readonly XlsRec[], op: number): number => records.reduce((at, item, i) => (item.op === op ? i : at), -1);
function swap(records: XlsRec[], op: number, next: readonly XlsRec[]): void {
	const first = records.findIndex((item) => item.op === op);
	const kept = records.filter((item) => item.op !== op);
	const at = first < 0 ? 1 : first;
	records.splice(0, records.length, ...kept.slice(0, at), ...next.map((item) => rec(op, item.data.slice())), ...kept.slice(at));
}

/** Write an edited workbook from `graphToWorkbook` back into the Graph stream it came from. */
export function workbookToGraph(stream: Uint8Array, workbook: XlsDocument): Uint8Array {
	const graph = split(stream);
	const sheet = workbook.sheets.find((item) => item.name === DATASHEET) ?? refuse(`A Graph chart needs its sheet ${DATASHEET}`);
	const chartSheet = workbook.sheets.find((item) => item.charts.length && item !== sheet) ?? refuse('A Graph chart needs its chart sheet');
	if (workbook.sheets.length !== 2) refuse('A Graph chart has one datasheet and no other sheets');
	const model = parseXlsStream(readCompoundFileStream(workbook.serialize(), ['Workbook'])!);
	const charts = model.substreams.filter((item) => item.kind === 0x20);
	if (charts.length !== 1) refuse('A Graph object holds one chart');
	const { records } = charts[0]!;
	const units = records.findIndex((item) => item.op === OP.units);
	const end = blockEnd(records, records.findIndex((item) => item.op === OP.chart));
	const body = records.slice(units, end + 1).filter(({ op }) => op < 0x0850 || op > 0x08ff || op === OP.labelContents).map(wideText).map(graphFont);

	const old = new Map(readCells(graph.datasheet).map((cell) => [cell.row * 256 + cell.col, cell]));
	const codes = new Map([...formatCodes(model.globals)].map(([id, code]) => [code, id]));
	const cells = new Map<number, Cell>();
	for (const { row, col, value, style } of sheet.cells) {
		if (value === null) continue;
		if (row > 3999) refuse('A Graph datasheet has at most 4000 rows');
		const format = codes.get(style.numFmt) ?? (style.numFmt === 'General' ? 0 : (old.get(row * 256 + col)?.format ?? 0));
		cells.set(row * 256 + col, { row, col, format, value: plain(value) });
	}
	const chart = chartSheet.charts[0]!;
	const { series } = chart;
	const areas = series.map((item) => area(item.values.formula));
	let rows = inRows(graph.datasheet);
	if (rows && areas.some((item) => item.lastRow > item.firstRow)) rows = false;
	else if (!rows && areas.some((item) => item.lastCol > item.firstCol)) rows = true;
	const indexOf = (item: ReturnType<typeof area>, what: string): number => {
		if (rows ? item.firstRow !== item.lastRow || item.firstCol !== 1 : item.firstCol !== item.lastCol || item.firstRow !== 1)
			refuse(`${what} of a Graph chart must be a whole row or column of ${DATASHEET}, starting at its second cell`);
		return rows ? item.firstRow : item.firstCol;
	};
	const custom = series.some(({ errorBars: { x, y } = {} }) => x?.type === 'custom' || y?.type === 'custom');
	if (custom) refuse('A Graph chart cannot store custom lengths of error bars');
	const blocks = [...seriesBlocks(body)];
	// Rows of categories the object came with. Graph keeps their numbers, but always shows the first row.
	const known = new Set([...seriesBlocks(graph.body)].flatMap(({ parts }) => parts.filter(({ id }) => id === 2).map(({ index }) => viewOf(graph.body[index]!.data).getUint16(6, true))));
	series.forEach((item, i) => {
		const own = indexOf(areas[i]!, 'Values');
		const categories = item.categories?.formula === undefined ? 0 : indexOf(area(item.categories.formula), 'Categories');
		if (categories && !known.has(categories)) refuse(`Categories of a Graph chart must be in the first row or column of ${DATASHEET}`);
		const sizes = chart.groups[item.group]!.type === 'bubble' ? indexOf(area(item.bubbleSizes?.formula), 'Bubble sizes') : 0;
		const header = rows ? own * 256 : own;
		const name = item.name;
		if (name?.formula === undefined) cells.set(header, { row: rows ? own : 0, col: rows ? 0 : own, format: 0, value: name?.text ?? `Series${i + 1}` });
		else {
			const at = area(name.formula);
			if (at.firstRow * 256 + at.firstCol !== header) refuse('The name of a Graph series must be in the first cell of its row or column');
		}
		for (const part of blocks[i]?.parts ?? []) {
			const data = body[part.index]!.data;
			const next = data.slice(0, 8);
			next.set([1, 2, 0], 1);
			viewOf(next).setUint16(6, part.id === 2 ? categories : part.id === 3 ? sizes : own, true);
			body[part.index] = rec(OP.reference, next);
		}
	});
	// Other references, such as those of titles, hold literal text here.
	const linked = body.some(({ op, data }) => op === OP.reference && data.length > 8);
	if (linked) refuse('Titles of a Graph chart cannot be linked to cells');

	const sorted = [...cells.values()].sort((a, b) => a.row - b.row || a.col - b.col);
	const width = sorted.reduce((most, cell) => Math.max(most, cell.col + 1), 1);
	const height = sorted.reduce((most, cell) => Math.max(most, cell.row + 1), 1);
	// Lines that were hidden stay so; new ones after the last line are shown.
	const { height: oldHeight, width: oldWidth } = extentOf(graph);
	const include = (item: XlsRec, count: number, known: number): XlsRec => {
		const view = viewOf(item.data);
		if (item.data.length < 4) return rec(item.op, new ByteWriter().u16(0).u16(count).done());
		const copy = item.data.slice();
		const before = view.getUint16(copy.length - 2, true);
		if (count > known && before < known) return rec(item.op, new ByteWriter().bytes(copy).u16(known).u16(count).done());
		if (count > known || (copy.length === 4 && count < before)) viewOf(copy).setUint16(copy.length - 2, count, true);
		return rec(item.op, copy);
	};
	const datasheet: XlsRec[] = [];
	let written = false;
	for (const item of graph.datasheet) {
		const { op, data } = item;
		if (op === OP.label || op === OP.number || op === 0x0001) continue;
		if (op === OP.excludeRows) datasheet.push(include(item, height, oldHeight));
		else if (op === OP.excludeColumns) datasheet.push(include(item, width, oldWidth));
		else if (op === OP.orient) {
			const copy = data.slice();
			copy[0] = rows ? 1 : 0;
			datasheet.push(rec(op, copy), ...sorted.map(writeCell));
			written = true;
		} else datasheet.push(item);
	}
	if (!written) refuse('Graph chart is damaged');
	const globals = [...graph.globals];
	const pick = (op: number): XlsRec[] => model.globals.filter((item) => item.op === op);
	if (pick(OP.font).length) swap(globals, OP.font, pick(OP.font));
	swap(globals, OP.format, pick(OP.format));
	const palette = pick(OP.palette);
	const head = [...graph.head];
	if (palette.length) {
		const at = head.findIndex((item) => item.op === OP.palette);
		if (at >= 0) head[at] = palette[0]!;
		else head.push(palette[0]!);
	}
	const data = head.findIndex((item) => item.op === OP.palette || item.op === 0x105c);
	const at = graph.head.length && data >= 0 ? Math.max(...head.map((item, i) => (item.op === OP.palette || item.op === 0x105c ? i : 0))) + 1 : head.length;
	const tail = graph.tail.map((item) => {
		if (item.op !== OP.dimensions || item.data.length < 12) return item;
		const copy = item.data.slice();
		viewOf(copy).setUint32(4, Math.max(0, width - 1), true);
		viewOf(copy).setUint16(10, Math.max(0, height - 1), true);
		return rec(item.op, copy);
	});
	// Contents of data labels are an extension, which has to be announced.
	if (body.some(({ op }) => op === OP.labelContents) && ![...head, ...body].some(({ op }) => op === OP.extensions))
		body.unshift(rec(OP.extensions, new ByteWriter().u16(OP.extensions).u16(0).u8(0x0a).u8(0x0a).u16(3).u16(0x0850).u16(0x085a).u16(0x0861).u16(0x0861).u16(0x086a).u16(0x086b).done()));
	keepColors(body, head);
	const start = join(globals).length;
	for (const item of globals)
		if (item.op === OP.boundSheet && item.data.length >= 4) {
			item.data = item.data.slice();
			viewOf(item.data).setUint32(0, start, true);
		}
	return join([...globals, ...head.slice(0, at), ...datasheet, ...head.slice(at), ...body, ...tail]);
}
/** Graph reads the text of series and titles in UTF-16 only, and marks every reference. */
function wideText(record: XlsRec): XlsRec {
	const { op, data } = record;
	if (op === OP.reference && data.length === 8) {
		const own = data.slice();
		own[2] = own[2]! | 2;
		return rec(op, own);
	}
	if (op !== OP.seriesText || data.length < 4 || data[3]! & 1) return record;
	const text = Array.from(data.subarray(4, 4 + data[2]!), (code) => String.fromCharCode(code)).join('');
	return rec(op, new ByteWriter().u16(0).u8(text.length).u8(1).chars(text, true).done());
}
function graphFont(record: XlsRec): XlsRec {
	const index = record.op === OP.fontX && record.data.length >= 2 ? viewOf(record.data).getUint16(0, true) : 0;
	return index > 0 && index < 5 ? rec(record.op, new ByteWriter().u16(index - 1).done()) : record;
}
/** Graph paints with palette entries only, so each colour of the chart needs an entry of its own. */
function keepColors(body: XlsRec[], head: XlsRec[]): void {
	const at = head.findIndex((item) => item.op === OP.palette);
	const palette = head[at]?.data.slice();
	if (!palette || palette.length < 226) return;
	const entries = viewOf(palette);
	// Record type, then the offsets of colours and of their palette indexes.
	const fields = new Map([
		[0x1007, [[0, 10]]],
		[0x1009, [[0, 12], [4, 14]]],
		[0x100a, [[0, 12], [4, 14]]],
	]);
	const uses = body.flatMap((record) => (fields.get(record.op) ?? []).filter(([, index]) => record.data.length >= index! + 2).map(([color, index]) => ({ record, color: color!, index: index! })));
	const taken = new Set(uses.map(({ record, index }) => viewOf(record.data).getUint16(index, true)));
	for (const { record, color, index } of uses) {
		const view = viewOf(record.data);
		const slot = view.getUint16(index, true);
		const rgb = view.getUint32(color, true) & 0xffffff;
		const same = (i: number): boolean => (entries.getUint32(2 + i * 4, true) & 0xffffff) === rgb;
		if (slot < 8 || slot > 63 || same(slot - 8)) continue;
		const all = Array.from({ length: 56 }, (_, i) => i);
		// Entries 24 to 39 supply the automatic colours of series.
		const found = all.find(same) ?? all.reverse().find((i) => !taken.has(i + 8) && (i < 16 || i > 31));
		if (found === undefined) continue;
		entries.setUint32(2 + found * 4, rgb, true);
		taken.add(found + 8);
		record.data = record.data.slice();
		viewOf(record.data).setUint16(index, found + 8, true);
	}
	head[at] = rec(OP.palette, palette);
}
const plain = (value: XlsCellValue): string | number => (typeof value === 'number' ? value : typeof value === 'object' && value ? value.error : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value));
function area(formula: string | undefined): NonNullable<ReturnType<typeof parseReference>>[number] {
	const found = formula === undefined ? undefined : parseReference(formula);
	if (found?.length !== 1 || found[0]!.sheet !== DATASHEET) refuse(`Data of a Graph chart must be one range of ${DATASHEET}`);
	return found[0]!;
}
