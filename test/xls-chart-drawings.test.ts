import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseOle2, parseXls, UnsupportedOle2EditError, type XlsBounds, type XlsChartInput, type XlsChartNode, type XlsDocument } from '../src/index.js';
import { XlsDrawing, XlsDrawingGroup } from '../src/legacy-excel-drawing.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';
import { bmpImage } from './helpers/images.js';

const load = (): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-chart-drawings.xls', import.meta.url))));
const chartOf = (document: XlsDocument, name: string): XlsChartNode => document.sheets.find((item) => item.name === name)!.charts[0]!;
const rounded = (bounds: XlsBounds | undefined): number[] => [bounds!.left, bounds!.top, bounds!.width, bounds!.height].map(Math.round);
const byName = (chart: XlsChartNode, name: string) => chart.shapes.find((shape) => shape.name === name)!;

function refuses(document: XlsDocument, run: () => void, reason: string): void {
	const { revision } = document;
	const before = document.serialize();
	expect(run).toThrow(UnsupportedOle2EditError);
	expect(run).toThrow(reason);
	expect(document.revision).toBe(revision);
	expect(document.serialize()).toEqual(before);
}
function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}
function column(): { document: XlsDocument; chart: XlsChartNode } {
	const document = createXls({ sheets: ['Data'] });
	const sheet = document.sheets[0]!;
	sheet.setCells([1, 2, 3].map((value, row) => ({ row, col: 0, value })));
	return { document, chart: sheet.insertChart({ type: 'column', series: [{ values: 'Data!$A$1:$A$3' }] }, { row: 1, col: 2 }) };
}

describe('XLS shapes in charts', () => {
	it('reads the shapes Excel drew in a chart and a chart sheet', () => {
		const document = load();
		const chart = chartOf(document, 'Plain');
		expect(chart.unsupported).toEqual([]);
		expect(chart.shapes.map(({ name, kind, text, bounds }) => [name, kind, text, rounded(bounds)])).toEqual([
			['Box', 'shape', 'In chart', [30, 40, 91, 50]],
			['Text', 'textBox', 'Note', [151, 20, 80, 30]],
			['Line', 'line', '', [10, 10, 91, 91]],
			['Group', 'group', '', [205, 125, 90, 70]],
			['A', 'shape', '', [201, 121, 40, 30]],
			['B', 'shape', '', [251, 151, 40, 40]],
		]);
		expect(byName(chart, 'Box').snapshot).toMatchObject({ rotation: 15, fill: { color: { rgb: 'FF0000' } } });
		expect(byName(chart, 'Box').snapshot.anchor).toBeUndefined();
		expect(byName(chart, 'Box').snapshot.position!.left).toBeCloseTo(0.085, 2);
		expect(byName(chart, 'Group').snapshot.members).toHaveLength(2);
		const [round] = chartOf(document, 'Chart').shapes;
		expect([round!.type, round!.chartId]).toEqual(['roundedRectangle', 0]);
		// Excel 16 reports 99.9, 49.9, 199.9, 99.9 for it, as it was drawn.
		expect(rounded(round!.bounds)).toEqual([100, 50, 200, 99]);
	});

	it('changes and removes them', () => {
		const document = load();
		const chart = chartOf(document, 'Plain');
		const box = byName(chart, 'Box');
		box.format({ rotation: 0, fill: { color: { rgb: '00FF00' } } });
		box.place({ left: 50, width: 70 });
		box.text = 'Changed';
		expect([rounded(box.bounds), box.text]).toEqual([[50, 40, 70, 50], 'Changed']);
		byName(chart, 'Text').remove();
		byName(chart, 'Group').ungroup();
		expect(chart.shapes.map((shape) => shape.name)).toEqual(['Box', 'Line', 'A', 'B']);
		byName(chart, 'A').order('front');
		expect(chart.shapes.at(-1)!.name).toBe('A');
		refuses(document, () => box.place({ row: 1, col: 1 }), 'chart-shapes-have-no-cells');
		refuses(document, () => box.place({ left: 400 }), 'object-outside-chart');
		refuses(document, () => box.place({ left: -1 }), 'invalid-placement');
		const [round] = chartOf(document, 'Chart').shapes;
		round!.place({ left: 20 });
		expect(Math.round(round!.bounds!.left)).toBe(20);
		// Its distance in the file counts from 4 points further out.
		const { width } = round!.snapshot.position!;
		expect((round!.snapshot.position!.left * round!.bounds!.width) / width).toBeCloseTo(24, 0);
		reopen(document);
	});

	it('draws every kind of shape', () => {
		const { document, chart } = column();
		const note = chart.insertShape('textBox', { left: 200, top: 10, width: 100, height: 30, text: 'Peak' });
		const oval = chart.insertShape('ellipse', { left: 250, top: 60, width: 60, height: 40, fill: { picture: { data: bmpImage(4, 3) } } });
		const link = chart.insertConnector('straight', { shapeId: note.id, site: 2 }, { shapeId: oval.id, site: 0 }, { line: { end: { type: 'triangle' } } });
		expect(link.snapshot).toMatchObject({ kind: 'connector', from: { shapeId: note.id, site: 2 } });
		oval.place({ left: 200 });
		expect(rounded(link.bounds)[0]).toBe(230);
		chart.insertConnector('line', { left: 5, top: 5 }, { left: 340, top: 5 });
		chart.insertFreeform({ steps: [{ move: [0, 0] }, { line: [30, 0] }, { line: [15, 20] }, { close: true }] }, { left: 100, top: 100 });
		chart.insertWordArt('Word', { left: 20, top: 150, width: 80, height: 30 });
		const group = chart.groupShapes([note.id, oval.id], 'Both');
		expect(group.snapshot.members).toEqual([note.id, oval.id]);
		expect(chart.shapes.map((shape) => shape.kind)).toEqual(['group', 'textBox', 'shape', 'connector', 'line', 'freeform', 'wordArt']);
		refuses(document, () => chart.insertShape('rectangle', { top: 5 } as never), 'invalid-placement');
		refuses(document, () => chart.insertShape('rectangle', { left: 5, top: 5, row: 1 } as never), 'chart-shapes-have-no-cells');
		refuses(document, () => chart.insertConnector('line', { row: 1, col: 1 } as never, { left: 1, top: 1 }), 'chart-shapes-have-no-cells');
		// Shapes of the sheet and of its charts have ids of their own.
		expect(document.sheets[0]!.insertShape('rectangle', { row: 30, col: 0 }).id).toBe(2);
		expect(document.sheets[0]!.shapes).toHaveLength(1);
		reopen(document);
	});

	it('gives a chart Excel never saw a place for its plot area', () => {
		const { document, chart } = column();
		const plot = (): number[] => {
			const stream = Buffer.from(parseOle2(document.serialize()).getStream('Workbook')!);
			for (let at = 0; at + 4 <= stream.length; at += 4 + stream.readUInt16LE(at + 2))
				if (stream.readUInt16LE(at) === 0x1041) return [0, 4, 8, 12].map((i) => stream.readInt32LE(at + 6 + i));
			return [];
		};
		expect(plot()).toEqual([0, 0, 0, 0]);
		chart.insertShape('rectangle', { left: 10, top: 10, width: 50, height: 20 });
		const [left, top, width, height] = plot() as [number, number, number, number];
		expect(left > 200 && top > 200 && left + width < 3600 && top + height < 3700).toBe(true);
		chart.setTitle('Title');
		expect(plot()[1]).toBeGreaterThan(top + 400);
		chart.setLegend(null);
		expect(plot()[2]).toBeGreaterThan(width);
		reopen(document);
	});

	// The rows of a chart meant to be 260 points high were 255 high on the screen of that Excel.
	it.each([96, 192])('places it where Excel 16 did in a chart of 420 by 255 points at %d dpi', (dpi) => {
		// Left, top, width and height that Excel gave the plot area, without its labels, of files made by this code: at 96 and at 192 dpi.
		const measured: [string, Partial<XlsChartInput>, number, readonly number[], readonly number[]][] = [
			['column', {}, 3, [26.8, 15.5, 348, 201.8], [26.5, 14.5, 347.5, 204]],
			['titled', { title: 'A title' }, 3, [26.8, 47, 348, 170.3], [26.5, 46, 347.5, 172.5]],
			['bar', { type: 'bar' }, 3, [39.5, 7.3, 328.5, 210], [39.5, 6.5, 327.5, 212]],
			['line', { type: 'line', legend: 'bottom' }, 3, [26.8, 15.5, 378.8, 180.8], [26.5, 14.5, 379.5, 185]],
			['top', { legend: 'top', title: 'A title' }, 3, [26.8, 68, 378.8, 149.3], [26.5, 65, 379.5, 153.5]],
			['left', { legend: 'left' }, 3, [57.5, 15.5, 348, 201.8], [58.5, 14.5, 347.5, 204]],
			['pie', { type: 'pie', title: 'A title' }, 1, [96.5, 50.8, 177.8, 177.8], [95, 50.5, 178, 178]],
			['ring', { type: 'doughnut' }, 1, [83, 21.5, 204.8, 204.8], [81.5, 21, 205.5, 205.5]],
			['radar', { type: 'radar' }, 3, [96.5, 36.5, 174.8, 174.8], [94.5, 35, 177.5, 177.5]],
			// With its labels, at the box from which Excel counted the shapes. Not resolved: on a screen of 96 dpi Excel 16 counts them
			// from 1.8, 6.2, 373 and 231.3, so that this shape ends a few points from its place there.
			['solid', { options: { view3d: { rotation: 20, elevation: 15 } } as never }, 3, [6.2, 4.9, 367.8, 233.3], [6.2, 4.9, 367.8, 233.3]],
		];
		for (const [name, input, count, at96, at192] of measured) {
			const expected = dpi === 96 ? at96 : at192;
			const document = createXls({ sheets: ['Data'] });
			document.screenDpi = dpi;
			const sheet = document.sheets[0]!;
			const rows = [['', 'S1', 'S2', 'S3'], ...[0, 1, 2, 3].map((i) => [`Cat ${i + 1}`, 8 + i * 9, 15 + i * 9, 22 + i * 9 - (i === 3 ? 31 : 0)])];
			sheet.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
			const series = ['B', 'C', 'D'].slice(0, count).map((col) => ({ name: { formula: `Data!$${col}$1` }, values: `Data!$${col}$2:$${col}$5`, categories: 'Data!$A$2:$A$5' }));
			const chart = sheet.insertChart({ type: 'column', legend: 'right', ...input, series }, { row: 32, col: 0, width: 420, height: 255 });
			chart.insertShape('rectangle', { left: 60, top: 50, width: 60, height: 30 });
			const stream = Buffer.from(parseOle2(document.serialize()).getStream('Workbook')!);
			const at = stream.lastIndexOf(Buffer.from([0x41, 0x10, 0x12, 0]));
			const found = [414, 249, 414, 249].map((size, i) => (stream.readInt32LE(at + 6 + i * 4) / 4000) * size);
			found.forEach((value, i) => expect(Math.abs(value - expected[i]!), `${name} ${i}: ${found}`).toBeLessThan(1.5));
			// Excel goes on placing it by itself.
			const properties = stream.lastIndexOf(Buffer.from([0x44, 0x10, 4, 0]));
			expect(stream[properties + 4]! & 0x18).toBe(0);
		}
	});

	it('keeps them through sheet copies, chart edits and a protected save', () => {
		const { document, chart } = column();
		chart.insertShape('rectangle', { left: 10, top: 10, width: 50, height: 20, text: 'One', fill: { picture: { data: bmpImage(4, 3) } } });
		chart.setType('line');
		document.copySheet(0);
		document.sheets[0]!.charts[0]!.remove();
		const locked = parseXls(document.serialize({ password: 'pw' }), { password: 'pw' });
		const [kept] = locked.sheets[1]!.charts;
		expect(kept!.shapes.map((shape) => [shape.text, rounded(shape.bounds)])).toEqual([['One', [10, 10, 50, 20]]]);
		const stream = parseXlsStream(parseOle2(document.serialize()).getStream('Workbook')!);
		// The picture is stored once and still used by the copy.
		expect(new XlsDrawingGroup(stream.globals).entries()).toHaveLength(1);
		expect(new XlsDrawing([...stream.bounds.values()][1]!.records).shapes()).toHaveLength(1);
		kept!.shapes[0]!.remove();
		expect(kept!.shapes).toEqual([]);
		reopen(document);
	});

	it('reads and changes pictures and controls Excel put in charts', () => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-chart-pictures.xls', import.meta.url))));
		const [sheet, embedded] = [0, 1].map((index) => document.sheets[index]!.charts[0]!) as [XlsChartNode, XlsChartNode];
		for (const chart of [sheet, embedded]) {
			expect(chart.unsupported).toEqual([]);
			expect(chart.pictures.map(({ name, format }) => [name, format])).toEqual([['Picture 2', 'png']]);
			expect(chart.shapes.map(({ name }) => name)).toEqual(['Box']);
			chart.pictures[0]!.place({ left: 5, top: 5, width: 50, height: 40 });
			chart.pictures[0]!.replace(bmpImage(4, 3));
			expect(rounded(chart.pictures[0]!.bounds)).toEqual([5, 5, 50, 40]);
			expect(chart.pictures[0]!.data).toEqual(bmpImage(4, 3));
		}
		// Where Excel 16 reports them: the points of controls start at the corner of the sheet.
		expect(sheet.controls.map(({ bounds }) => rounded(bounds).slice(0, 2))).toEqual([[11, 53], [11, 63]]);
		expect(sheet.controls.map(({ kind, text }) => [kind, text])).toEqual([['checkBox', 'Check Box 1'], ['checkBox', 'Check Box 2']]);
		sheet.controls[0]!.set({ checked: true, linkedCell: 'Sheet1!C1' });
		sheet.controls[1]!.remove();
		const spin = sheet.insertControl('spinner', { left: 200, top: 150, value: 4, linkedCell: 'Sheet1!C2' });
		spin.place({ left: 220 });
		expect(Math.round(spin.bounds!.left)).toBe(220);
		expect(document.workbook.sheets[1]!.cells.filter(({ col }) => col === 2).map(({ value }) => value)).toEqual([true, 4]);
		refuses(document, () => sheet.insertControl('checkBox', { left: 1, top: 1, linkedCell: 'A1' }), 'invalid-object-reference');
		refuses(document, () => embedded.insertControl('checkBox', { left: 1, top: 1 }), 'charts-on-worksheets-hold-no-controls');
		reopen(document);
	});

	it('adds, copies and removes pictures in a chart', () => {
		const { document, chart } = column();
		const picture = chart.insertPicture(bmpImage(8, 6), { left: 20, top: 20, width: 60, height: 40, name: 'Logo', rotation: 90 });
		chart.insertPicture(bmpImage(8, 6, 3), { left: 100, top: 20 });
		expect(picture.snapshot).toMatchObject({ name: 'Logo', rotation: 90, format: 'bmp' });
		picture.adjust({ crop: { left: 0.25, top: 0, right: 0, bottom: 0 } });
		refuses(document, () => picture.place({ row: 1 } as never), 'chart-shapes-have-no-cells');
		document.sheets[0]!.copy();
		picture.remove();
		const opened = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.sheets.map((item) => item.charts[0]!.pictures.length)).toEqual([1, 2]);
		expect(opened.sheets[1]!.charts[0]!.pictures[0]!.data).toEqual(bmpImage(8, 6));
		for (const item of document.sheets) for (const each of item.charts[0]!.pictures) each.remove();
		expect(new XlsDrawingGroup(parseXlsStream(parseOle2(document.serialize()).getStream('Workbook')!).globals).entries()).toEqual([]);
		reopen(document);
	});

	it('formats the series of a pivot chart and leaves their data to the pivot table', () => {
		const document = load();
		const chart = chartOf(document, 'Pivot');
		expect(chart.unsupported).toEqual(['pivot chart']);
		chart.setSeries(0, { fill: { rgb: 'FF00FF' }, labels: { value: true } });
		chart.addTrendline(0, { type: 'linear' });
		chart.setErrorBars(0, 'y', { type: 'fixed', amount: 2 });
		chart.setSeries(1, { type: 'line', secondary: true });
		chart.insertShape('rectangle', { left: 10, top: 10, width: 50, height: 20 });
		expect(chart.series[0]).toMatchObject({ fill: { rgb: 'FF00FF' }, trendlines: [{ type: 'linear' }] });
		expect(chart.groups.map((group) => group.type)).toEqual(['column', 'line']);
		for (const change of [
			() => chart.setSeries(0, { name: 'Other' }),
			() => chart.setSeries(0, { values: 'Data!$C$2:$C$4' }),
			() => chart.setErrorBars(0, 'y', { type: 'custom', plus: [1], minus: [1] }),
			() => chart.addSeries({ values: [1] }),
			() => chart.removeSeries(0),
			() => chart.setType('scatter'),
		])
			refuses(document, change, 'pivot-chart');
		reopen(document);
	});
});
