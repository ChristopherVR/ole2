import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { graphToWorkbook, workbookToGraph } from '../src/chart-picture/graph-workbook.js';
import { ChartPainter } from '../src/chart-picture/painter.js';
import { paintChart } from '../src/chart-picture/index.js';
import { chartSource } from '../src/chart-picture/source.js';
import { parseOle2 } from '../src/index.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';

interface Case {
	names: string[];
	size: [number, number];
	/** Of the plot area without its labels, and of the legend, from the corner of the chart area. */
	plot: [number, number, number, number];
	legendBox?: [number, number, number, number];
}
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));
const cases = JSON.parse(new TextDecoder().decode(fixture('graph-layout.expected.json'))) as Case[];
const file = fixture('graph-layout.doc');
const pool = [...new Set(parseOle2(file).entries.map(({ name }) => name).filter((name) => /^_\d+$/.test(name)))];
const objects = pool.map((name) => {
	const stream = readCompoundFileStream(file, ['ObjectPool', name, 'Workbook'])!;
	const document = graphToWorkbook(stream);
	const chart = document.sheets.flatMap((sheet) => sheet.charts)[0]!;
	return { stream, document, chart, source: chartSource(document, chart.snapshot) };
});
/** The object of a case, found by the names of its series. */
const objectOf = ({ names }: Case): (typeof objects)[number] =>
	objects.find(({ source }) => {
		const p = new ChartPainter(source, 100, 100, new EmfCanvas(100, 100));
		return p.series.length === names.length && p.series.every(({ title }, i) => title === names[i]);
	})!;

describe('charts of Microsoft Graph', () => {
	it('shows only the lines of the datasheet that take part', () => {
		expect(objects).toHaveLength(cases.length);
		for (const item of cases) expect(objectOf(item)).toBeDefined();
	});
	it('puts plot areas where Graph does', () => {
		const away = cases.map((item) => {
			const { source } = objectOf(item);
			const [width, height] = item.size;
			const { inner } = paintChart(new EmfCanvas(width, height), source, width, height);
			const [x, y, w, h] = [item.plot[0] + 4, item.plot[1] + 4, item.plot[2], item.plot[3]];
			return Math.max(Math.abs(inner.x - x), Math.abs(inner.y - y), Math.abs(inner.x + inner.w - x - w), Math.abs(inner.y + inner.h - y - h));
		});
		expect(away.filter((value) => value < 3).length).toBeGreaterThanOrEqual(8);
		expect(Math.max(...away)).toBeLessThan(6);
	});
	it('keeps lines hidden that an edit does not touch', () => {
		const item = cases.find(({ names }) => names.length < 3)!;
		const { stream } = objectOf(item);
		const document = graphToWorkbook(stream);
		document.sheets.flatMap((sheet) => sheet.charts)[0]!.setTitle('New');
		const again = graphToWorkbook(workbookToGraph(stream, document));
		const chart = again.sheets.flatMap((sheet) => sheet.charts)[0]!;
		const p = new ChartPainter(chartSource(again, chart.snapshot), 100, 100, new EmfCanvas(100, 100));
		expect(chart.snapshot.title?.text).toBe('New');
		expect(p.series.map(({ title }) => title)).toEqual(item.names);
	});
});
