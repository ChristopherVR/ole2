import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError } from '../src/ole2-document-error.js';
import { createXls, parseCompoundFile, parseXls } from '../src/index.js';
import type { XlsPivotCube, XlsPivotCubeSource } from '../src/xls-document.js';
import type { XlsWorkbook } from '../src/types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

type Member = [name: string, caption: string];
interface Made {
	name: string;
	rows: string[];
	columns: string[];
	values: string[];
	show: string[];
	fields?: Record<string, { layout?: 'tabular'; subtotals?: boolean; blankLines?: boolean }>;
	cells: [Record<string, Member[]>, Record<string, number>][];
}
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-pivot-cube-properties.${name}`, import.meta.url)));
const asked = JSON.parse(new TextDecoder().decode(file('json'))) as { source: XlsPivotCubeSource; formats: Record<string, string>; properties: Record<string, Record<string, string>>; tables: Made[] };
const excel = parseXls(file('xls')).workbook;
const { source } = asked;
const known = (name: string): Made => asked.tables.find((table) => table.name === name)!;

const results = (table: Made, properties = true): XlsPivotCube => ({
	cells: table.cells.map(([at, values]) => ({
		at: Object.fromEntries(Object.entries(at).map(([hierarchy, path]) => [hierarchy, path.map(([name, caption]) => ({ name, caption, ...(properties && asked.properties[name] ? { properties: asked.properties[name] } : {}) }))])),
		values,
	})),
	formats: asked.formats,
});
const levels = (hierarchy: string, show: readonly string[]) =>
	source.hierarchies.find(({ name }) => name === hierarchy)!.levels!.map((level) => ({ ...level, properties: level.properties?.map((property) => ({ ...property, shown: show.includes(property.name) })) }));
const add = (table: Made, sheet: ReturnType<typeof parseXls>['sheets'][number], show = table.show): void =>
	sheet.addPivotTable({
		name: table.name,
		row: 7,
		col: 1,
		source: { ...source, hierarchies: source.hierarchies.map((item) => (item.levels ? { ...item, levels: levels(item.name, show) } : item)) },
		rows: table.rows,
		columns: table.columns,
		values: table.values.map((field) => ({ field })),
		fields: table.fields,
		cube: results(table),
	});
const fresh = (table: Made, show?: readonly string[]) => {
	const document = createXls();
	add(table, document.sheets[0]!, show as string[] | undefined);
	return document;
};

const cells = (workbook: XlsWorkbook, at: string | number): string[] =>
	(typeof at === 'number' ? workbook.sheets[at]! : workbook.sheets.find((sheet) => sheet.name === at)!).cells
		.map(({ row, col, value, xf }) => {
			const { numFmt, alignment } = workbook.xfs[xf]!;
			return `${String(row).padStart(3)},${col} ${JSON.stringify(typeof value === 'number' ? Number(value.toPrecision(12)) : value)} ${numFmt} ${alignment?.horizontal} ${alignment?.indent}`;
		})
		.sort();
const model = (workbook: XlsWorkbook, at: string | number) => {
	const sheet = typeof at === 'number' ? workbook.sheets[at]! : workbook.sheets.find(({ name }) => name === at)!;
	const [table] = sheet.pivotTables!;
	return { ...table, cube: { ...table!.cube, connection: undefined } };
};
const shown = (workbook: XlsWorkbook, at: string | number): string[] =>
	model(workbook, at).cube.hierarchies!.flatMap(({ levels: own = [] }) => own.flatMap(({ properties = [] }) => properties.filter((property) => property.shown).map(({ name }) => name))).sort();
/** Places on the rows that the conditional formats of a table name, and their cells. */
const formats = (bytes: Uint8Array, at: number) => {
	const stream = parseCompoundFile(bytes).getStream('Workbook')!;
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const places: number[] = [];
	for (let start = 0; start + 4 <= stream.length; start += 4 + view.getUint16(start + 2, true))
		if (view.getUint16(start, true) === 0x0864 && view.getUint16(start + 8, true) === 0x140d && view.getUint16(start + 16, true) & 1) places.push(view.getInt32(start + 20, true));
	return { places, ranges: parseXls(bytes).workbook.sheets[at]!.conditionalFormats.map(({ ranges }) => ranges) };
};
const reason = (run: () => void): string => {
	try {
		run();
	} catch (error) {
		if (error instanceof UnsupportedOle2EditError) return error.reason;
		throw error;
	}
	return 'none';
};

describe('properties of members as columns of pivot tables on cubes', () => {
	it('are read from tables of Excel', () => {
		for (const { name, show } of asked.tables) expect(shown(excel, name), name).toEqual([...show].sort());
	});

	it('stand in new tables as in those of Excel', () => {
		const document = createXls();
		const made = asked.tables.filter(({ name }) => name !== 'Moved');
		for (const table of made) add(table, document.addSheet(table.name));
		const saved = document.serialize();
		checkXlsPointers(saved);
		const { workbook } = parseXls(saved);
		for (const { name } of made) {
			expect(cells(workbook, name), name).toEqual(cells(excel, name));
			expect(model(workbook, name), name).toEqual(model(excel, name));
		}
	});

	it('move with their hierarchy, also without new values of them', () => {
		const table = known('Moved');
		for (const properties of [true, false]) {
			const document = parseXls(file('xls'));
			const at = document.workbook.sheets.findIndex(({ name }) => name === 'Rows');
			document.sheets[at]!.updatePivotTable('Rows', { rows: table.rows, columns: table.columns, cube: results(table, properties) });
			const saved = document.serialize();
			checkXlsPointers(saved);
			const { workbook } = parseXls(saved);
			expect(cells(workbook, 'Rows')).toEqual(cells(excel, 'Moved'));
			expect(shown(workbook, 'Rows')).toEqual([...table.show].sort());
		}
	});

	it('come and go with a change of the layout', () => {
		const table = known('Rows');
		const document = fresh(table, []);
		expect(shown(document.workbook, 0)).toEqual([]);
		const change = (show: readonly string[]) => document.sheets[0]!.updatePivotTable('Rows', { cube: { ...results(table), levels: { [table.rows[0]!]: levels(table.rows[0]!, show) } } });
		const plain = cells(document.workbook, 0);
		change(table.show);
		expect(cells(document.workbook, 0)).toEqual(cells(excel, 'Rows'));
		change([]);
		expect(cells(parseXls(document.serialize()).workbook, 0)).toEqual(plain);
	});

	it('stay through a refresh, a second save, a copy and the removal of a table', () => {
		const table = known('Tabular');
		let document = fresh(table);
		for (let round = 0; round < 2; round++) {
			document.sheets[0]!.refreshPivotTable('Tabular', { cube: results(table, round === 0) });
			document = parseXls(document.serialize());
			expect(cells(document.workbook, 0)).toEqual(cells(excel, 'Tabular'));
		}
		const copy = document.sheets[0]!.copy('Copy');
		copy.refreshPivotTable('Tabular', { cube: results(table) });
		expect(cells(document.workbook, 'Copy')).toEqual(cells(excel, 'Tabular'));
		document.sheets[0]!.removePivotTable('Tabular');
		const saved = document.serialize();
		checkXlsPointers(saved);
		const left = parseXls(saved).workbook;
		expect(left.sheets[0]!.pivotTables ?? []).toEqual([]);
		expect(shown(left, 'Copy')).toEqual(table.show);
	});

	it('keep the places of conditional formats of fields behind them', () => {
		const table = known('Format');
		const document = parseXls(file('xls'));
		const at = document.workbook.sheets.findIndex(({ name }) => name === 'Format');
		const before = formats(document.serialize(), at);
		expect(before.places).toEqual([2]);
		document.sheets[at]!.refreshPivotTable('Format', { cube: results(table) });
		expect(formats(document.serialize(), at)).toEqual(before);
		// The other way round it stands before them.
		document.sheets[at]!.updatePivotTable('Format', { rows: [...table.rows].reverse(), cube: results(table) });
		expect(formats(document.serialize(), at).places).toEqual([0]);
	});

	it('are kept above a table and forgotten outside of it', () => {
		const table = known('Tabular');
		const [city, kind] = table.rows as [string, string];
		for (const [away, kept] of [[{ rows: [kind], pages: [city] }, true], [{ rows: [kind] }, false]] as const) {
			const document = fresh(table);
			const sheet = document.sheets[0]!;
			const inner = table.cells.filter(([at]) => !at[city]);
			sheet.updatePivotTable('Tabular', { ...away, cube: results({ ...table, cells: inner }) });
			expect(document.workbook.sheets[0]!.cells.some(({ value }) => value === 'Region')).toBe(false);
			sheet.updatePivotTable('Tabular', { rows: [city, kind], pages: [], cube: { ...results(table), levels: { [city]: source.hierarchies.find(({ name }) => name === city)!.levels! } } });
			expect(shown(parseXls(document.serialize()).workbook, 0)).toEqual(kept ? table.show : []);
		}
	});

	it('are refused where a value or the property itself is not known', () => {
		const table = known('Tabular');
		const document = fresh(table, []);
		const before = document.serialize();
		const [city] = table.rows;
		const change = (name: string, properties: boolean) =>
			reason(() => document.sheets[0]!.updatePivotTable('Tabular', { cube: { ...results(table, properties), levels: { [city!]: levels(city!, []).map((level) => ({ ...level, properties: [{ name, caption: 'x', shown: true }] })) } } }));
		expect(change(table.show[0]!, false)).toBe('pivot-cube-needs-properties');
		expect(change('[Place].[City].[City].[Colour]', true)).toBe('pivot-field-not-found');
		expect(change(table.show[0]!, true)).toBe('none');
		expect(before.length).toBeGreaterThan(0);
	});

	it('take a time that grows with the members', () => {
		const [town, value] = ['[Place].[Town]', '[Measures].[Units]'];
		const members = Array.from({ length: 8000 }, (_, i) => ({ name: `${town}.&[${i}]`, caption: `Town ${i}`, properties: { [`${town}.[Town].[Mayor]`]: `Mayor ${i % 3000}` } }));
		const document = createXls();
		const start = performance.now();
		document.sheets[0]!.addPivotTable({
			name: 'Large',
			row: 7,
			col: 1,
			source: {
				cube: 'Sales',
				connection: 'Provider=MSOLAP;Data Source=C:\\Cubes\\sales.cub',
				hierarchies: [
					{ name: town, caption: 'Town', kind: 'attribute', all: `${town}.[All]`, dimension: '[Place]', levels: [{ name: `${town}.[Town]`, caption: 'Town', properties: [{ name: `${town}.[Town].[Mayor]`, caption: 'Mayor', shown: true }] }] },
					{ name: value, caption: 'Units', kind: 'measure' },
				],
			},
			rows: [town],
			values: [{ field: value }],
			cube: { cells: [{ values: { [value]: 1 } }, ...members.map((member, i) => ({ at: { [town]: [member] }, values: { [value]: i } }))] },
		});
		expect(performance.now() - start).toBeLessThan(10000);
		expect(document.workbook.sheets[0]!.cells.filter(({ value: text }) => text === 'Mayor 2999')).toHaveLength(2);
	});
});
