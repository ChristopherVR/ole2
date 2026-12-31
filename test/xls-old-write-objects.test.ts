import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import type { XlsWorkbook } from '../src/legacy-excel-workbook-types.js';
import { Ole2DocumentError, UnsupportedOle2EditError } from '../src/ole2-document-base.js';
import { Ole2ParseError } from '../src/ole2-parser-types.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';

const folder = new URL('./fixtures/xls/', import.meta.url);
const read = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`${name}.xls`, folder)));
const open = (name: string): XlsDocument => parseXls(read(name));
type Sheet = XlsWorkbook['sheets'][number];

/** The workbook after a way through an older format, as Excel 97 and later see it. */
const upgraded = (bytes: Uint8Array): XlsWorkbook => {
	const document = parseXls(bytes);
	document.upgradeToBiff8();
	return parseXls(document.serialize()).workbook;
};
const through = (name: string, version: 3 | 4, sheet?: number) => {
	const { bytes, lost } = open(name).toBiff(version, sheet === undefined ? {} : { sheet });
	return { workbook: upgraded(bytes), lost: lost.map(({ part }) => part) };
};
const sheetOf = (workbook: XlsWorkbook, name: string): Sheet => workbook.sheets.find((sheet) => sheet.name === name)!;
const at = (name: string, sheet: string): number => open(name).workbook.sheets.findIndex((item) => item.name === sheet);

const chartsOf = (sheet: Sheet) =>
	sheet.charts.map(({ type, title, legend, groups, series, axes, chartArea }) => ({
		type, title: title?.text, legend: legend?.position, chartArea,
		groups: groups.map((group) => ({ type: group.type, gap: group.gap, overlap: group.overlap, secondary: group.secondary })),
		series: series.map(({ name, values, categories, group, fill, line }) => ({ name: name?.text, values: values?.formula?.replace(/.*!/, ''), categories: categories?.formula?.replace(/.*!/, ''), group, fill, line })),
		axes: [axes.category, axes.value].map((axis) => axis && { title: axis.title?.text, lines: axis.majorGridlines, minimum: axis.minimum, maximum: axis.maximum }),
	}));
const shapesOf = (sheet: Sheet) =>
	sheet.shapes.map(({ kind, type, anchor, hidden, text, flipH, flipV, line }) => ({
		kind, type, hidden, flipH, flipV, text: text?.text, line: line?.visible, dash: line?.dash, end: line?.end?.type,
		from: anchor && [anchor.from.row, anchor.from.col], to: anchor && [anchor.to.row, anchor.to.col],
	}));

describe('drawings and charts written for Excel 3 and 4', () => {
	it.each([3, 4] as const)('come back from Excel %i as from Excel 5.0/95', (version) => {
		const name = 'workbook-objects';
		const five = sheetOf(upgraded(open(name).toBiff5().bytes), 'Charts');
		const { workbook, lost } = through(name, version, version === 3 ? at(name, 'Charts') : undefined);
		// A file of Excel 3 does not have the sheet with the values. The ring of a doughnut has no hole.
		const known = chartsOf(five).map((chart) => ({
			...chart,
			...(chart.type === 'doughnut' ? { type: 'pie', groups: chart.groups.map((group) => ({ ...group, type: 'pie' })) } : {}),
			series: chart.series.map((series) => (version === 3 ? { ...series, values: undefined, categories: undefined } : series)),
		}));
		const after = chartsOf(version === 3 ? workbook.sheets[0]! : sheetOf(workbook, 'Charts'));
		expect(after.length).toBeGreaterThan(5);
		// Excel 3 has no radar and surface charts.
		expect(after).toEqual(known.filter(({ type }) => version === 4 || !/radar|surface/i.test(type ?? '')));
		expect(lost).toContain('holes of doughnut charts');
		expect(lost.includes('references of charts, only their values kept')).toBe(version === 3);
		const cached = (sheet: Sheet) => sheet.charts.map(({ series }) => series.map(({ values }) => values?.cache));
		if (version === 4) expect(cached(sheetOf(workbook, 'Charts'))).toEqual(cached(five));
	});

	it('keep shapes, texts, groups and pictures', () => {
		for (const sheet of ['Drawings']) {
			const five = sheetOf(upgraded(open('workbook-biff5-source').toBiff5().bytes), sheet);
			const four = through('workbook-biff5-source', 4);
			expect(shapesOf(sheetOf(four.workbook, sheet))).toEqual(shapesOf(five));
			const three = through('workbook-biff5-source', 3, at('workbook-biff5-source', sheet));
			expect(shapesOf(three.workbook.sheets[0]!)).toEqual(shapesOf(five).filter(({ type, kind }) => kind !== 'freeform' && type !== 'freeform'));
			expect(three.lost).toContain('drawings');
			expect(four.lost).not.toContain('drawings');
		}
		const [five, four] = [upgraded(open('workbook-objects').toBiff5().bytes), through('workbook-objects', 4).workbook];
		const pictures = (workbook: XlsWorkbook) => workbook.sheets.map((sheet) => (sheet.pictures ?? []).map(({ data, format }) => [format, data?.length]));
		expect(pictures(five).flat().length).toBeGreaterThan(0);
		expect(pictures(four)).toEqual(pictures(five));
	});

	it('keep chart sheets, texts and arrows in charts for Excel 4', () => {
		const { workbook, lost } = through('workbook-chart-drawings', 4);
		const five = upgraded(open('workbook-chart-drawings').toBiff5().bytes);
		expect(workbook.sheets.map(({ name, kind }) => [name, kind])).toEqual(five.sheets.map(({ name, kind }) => [name, kind]));
		const drawn = (source: XlsWorkbook) => source.sheets.flatMap(({ charts }) => charts.flatMap(({ shapes = [] }) => shapes.flatMap((shape) => ('text' in shape && shape.text && shape.type === 'textBox') || shape.type === 'line' ? [[shape.type, shape.text?.text, shape.line?.end?.type]] : [])));
		expect(drawn(workbook).length).toBeGreaterThan(0);
		expect(drawn(workbook)).toEqual(drawn(five));
		expect(lost).toContain('drawings in charts');
		expect(through('workbook-chart-drawings', 3).lost).toContain('chart sheets');
	});

	it('are still left out for Excel 2', () => {
		const { lost } = open('workbook-objects').toBiff(2, { sheet: at('workbook-objects', 'Charts') });
		expect(lost.map(({ part }) => part)).toContain('charts');
	});

	it('fail cleanly for changed bytes', () => {
		const file = open('workbook-chart-drawings').toBiff5().bytes;
		// Object and chart records, where the changes go.
		const places: number[] = [];
		for (let i = 0; i + 4 < file.length; i++) if (file[i + 1] === 0x10 && file[i]! < 0x60 && file[i + 3] === 0 && file[i + 2]! < 60) places.push(i);
		let seed = 5;
		const next = (limit: number): number => (seed = (seed * 48271) % 0x7fffffff) % limit;
		let written = 0;
		for (let run = 0; run < 300; run++) {
			const changed = new Uint8Array(file);
			for (let i = 0; i <= run % 3; i++) changed[places[next(places.length)]! + 2 + next(40)] = next(256);
			try {
				const { bytes } = parseXls(changed).toBiff(4);
				written++;
				parseXls(bytes).upgradeToBiff8();
			} catch (error) {
				if (!(error instanceof Ole2DocumentError || error instanceof UnsupportedOle2EditError || error instanceof Ole2ParseError)) throw new Error(`run ${run}: ${error instanceof Error ? error.stack : String(error)}`);
			}
		}
		expect(written).toBeGreaterThan(50);
	});
});
