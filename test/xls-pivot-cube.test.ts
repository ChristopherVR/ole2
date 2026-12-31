import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError } from '../src/ole2-document-error.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsPivotCube, XlsPivotCubeCell } from '../src/xls-document.js';
import type { XlsWorkbook } from '../src/types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-cube.xls', import.meta.url)));
const original = parseXls(input).workbook;
const position = (name: string): number => original.sheets.findIndex((sheet) => sheet.name === name);
const table = (name: string) => original.sheets[position(name)]!.pivotTables![0]!;

// The sales behind the cube: region, city, item and year by their letters.
const SALES =
	'NeT1 SaM9 NsS1 SoM1 EiR9 NeM9 EiR9 NeR1 EiT1 SeS1 NsM0 SoR9 SeR1 NeS1 SaS9 NeR9 NsS1 SeS1 SoM9 SoS0 NeS1 EiM0 NsM0 EiT0 NeS9 NeT0 EiT0 SaM1 SeT0 EiS0 NeS1 NeT0 NeM0 SaT0 NeM9 NsT1 NsT1 SeM0 NsR0 EiS9 NeS0 NsS0 NeM0 NsT0 SoM9 SaM0 NeT1 SeT0 SoS9 EiR0 EiR0 EiR0 SaT0 EiT0 EiR1 NsS1 SeS0 NsM9 NeT0 SoT9'
		.split(' ')
		.map((code, i) => {
			const pick = (list: string, at: number): string => list.split(' ').find((word) => word.startsWith(code[at]!))!;
			const city = { Ns: 'Oslo', Ne: 'Bergen', So: 'Rome', Sa: 'Bari', Se: 'Lecce', Ei: 'Riga' }[code.slice(0, 2)]!;
			return { region: pick('North South East', 0), city, item: pick('Tea Milk Rice Salt', 2), year: { 9: '2019', 0: '2020', 1: '2021' }[code[3]!]!, units: 3 + ((i * 7) % 41), price: 1.5 * (i % 5) + 1 };
		});
type Sale = (typeof SALES)[number];

const LEVELS: Record<string, (keyof Sale)[]> = { '[Place].[Geo]': ['region', 'city'], '[Place].[Region]': ['region'], '[Goods].[Item]': ['item'], '[Time].[Yr]': ['year'] };
const STEPS = ['[Place].[Geo].[Region Level]', '[Place].[Geo].[City Level]'];

/** What a query of the cube would return: every place with sales, members in order of their names. */
function results(axes: readonly (readonly string[])[], open: (path: readonly string[]) => boolean, sales = SALES): XlsPivotCubeCell[] {
	const cells: XlsPivotCubeCell[] = [];
	const step = (names: readonly string[], at: Record<string, { name: string; caption: string }[]>, rest: readonly Sale[]): void => {
		if (!rest.length) return;
		const [name, ...others] = names;
		if (name === undefined) {
			const units = rest.reduce((sum, sale) => sum + sale.units, 0);
			cells.push({ at, values: { '[Measures].[Units]': units, '[Measures].[Price]': Math.max(...rest.map((sale) => sale.price)) } });
			return;
		}
		const levels = LEVELS[name]!;
		const down = (path: { name: string; caption: string }[], own: readonly Sale[]): void => {
			step(others, path.length ? { ...at, [name]: path } : at, own);
			if (path.length === levels.length || (path.length && !open(path.map(({ caption }) => caption)))) return;
			const key = levels[path.length]!;
			for (const caption of [...new Set(own.map((sale) => String(sale[key])))].sort())
				down([...path, { name: `${levels.length > 1 ? STEPS[path.length] : name}.&[${caption}]`, caption }], own.filter((sale) => sale[key] === caption));
		};
		down([], rest);
	};
	step(axes.flat(), {}, sales);
	return cells;
}

const cells = (workbook: XlsWorkbook, name: string): string[] =>
	workbook.sheets[position(name)]!.cells
		.map(({ row, col, value, xf }) => `${String(row).padStart(3)},${col} ${JSON.stringify(value)} ${workbook.xfs[xf]!.numFmt}`)
		.sort();

const [GEO, REGION, ITEM, YEAR] = ['[Place].[Geo]', '[Place].[Region]', '[Goods].[Item]', '[Time].[Yr]'] as const;
const of = (year: string): Sale[] => SALES.filter((sale) => sale.year === year);
const open: XlsPivotCube = { cells: results([[GEO], [ITEM]], () => true, of('2020')) };
/** `North` has no cells below it, so that it is closed. */
const closed: XlsPivotCube = {
	cells: results([[REGION, ITEM], [YEAR]], () => false).filter(({ at }) => !(at![ITEM] && (at![REGION] as { caption: string }[] | undefined)?.[0]!.caption === 'North')),
};

const reason = (run: () => void): string | undefined => {
	try {
		run();
	} catch (error) {
		expect(error).toBeInstanceOf(UnsupportedOle2EditError);
		return (error as UnsupportedOle2EditError).reason;
	}
	return undefined;
};

describe('pivot tables on OLAP cubes', () => {
	it('reads the hierarchies, levels and members that the workbook knows', () => {
		const { hierarchies } = table('Open').cube!;
		expect(hierarchies.map(({ name, kind, axis }) => [name, kind, axis])).toEqual([
			['[Goods].[Item]', 'attribute', 'columns'],
			['[Place].[City]', 'attribute', undefined],
			['[Place].[Geo]', 'hierarchy', 'rows'],
			['[Place].[Region]', 'attribute', undefined],
			['[Time].[Yr]', 'attribute', 'pages'],
			['[Measures].[Units]', 'measure', 'values'],
			['[Measures].[Price]', 'measure', undefined],
			['[Measures].[Rows]', 'measure', undefined],
		]);
		expect(hierarchies[2]!.levels!.map(({ name, members }) => [name, members.map(({ caption }) => caption)])).toEqual([
			['[Place].[Geo].[Region Level]', ['East', 'North', 'South']],
			['[Place].[Geo].[City Level]', ['Riga', 'Bergen', 'Oslo', 'Bari', 'Lecce', 'Rome']],
		]);
		expect(hierarchies[4]!.page).toBe('2020');
	});

	it('refreshes tables as Excel did, with an open and a closed member', () => {
		const document = parseXls(input);
		document.sheets[position('Open')]!.refreshPivotTable('Open', { cube: open });
		document.sheets[position('Closed')]!.refreshPivotTable('Closed', { cube: closed });
		const after = document.workbook;
		for (const name of ['Open', 'Closed']) {
			expect(cells(after, name), name).toEqual(cells(original, name));
			expect(after.sheets[position(name)]!.pivotTables, name).toEqual([table(name)]);
		}
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	});

	it('opens other members and filters by another one as Excel did', () => {
		const document = parseXls(input);
		document.sheets[position('Open')]!.refreshPivotTable('Open', {
			cube: { cells: results([[GEO], [ITEM]], ([region]) => region === 'North', of('2021')), pages: { [YEAR]: { name: `${YEAR}.&[2021]`, caption: '2021' } } },
		});
		expect(cells(document.workbook, 'Open')).toEqual(cells(original, 'Open after'));
		checkXlsPointers(document.serialize());
	});

	it('moves hierarchies and adds others and a measure as Excel did', () => {
		const document = parseXls(input);
		document.sheets[position('Closed')]!.updatePivotTable('Closed', {
			rows: [YEAR, GEO],
			columns: [],
			pages: [ITEM],
			values: [{ field: '[Measures].[Units]' }, { field: '[Measures].[Price]' }],
			valuesAxis: 'rows',
			cube: {
				cells: results([[YEAR, GEO]], () => false),
				levels: { [GEO]: [{ name: STEPS[0]!, caption: 'Region Level' }, { name: STEPS[1]!, caption: 'City Level' }] },
				formats: { '[Measures].[Price]': '#,##0.00' },
			},
		});
		const after = document.workbook;
		expect(cells(after, 'Closed')).toEqual(cells(original, 'Closed after'));
		const { rows, pages, valuesAxis } = after.sheets[position('Closed')]!.pivotTables![0]!;
		expect({ rows, pages, valuesAxis }).toEqual({ rows: table('Closed after').rows, pages: table('Closed after').pages, valuesAxis: 'rows' });
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	});

	it('takes captions of known members, and refuses what it cannot follow', () => {
		const document = parseXls(input);
		const sheet = document.sheets[position('Open')]!;
		const captions = open.cells.map(({ at, values }) => ({ at: Object.fromEntries(Object.entries(at!).map(([name, path]) => [name, (path as { caption: string }[]).map(({ caption }) => caption)])), values }));
		sheet.refreshPivotTable('Open', { cube: { cells: captions } });
		expect(cells(document.workbook, 'Open')).toEqual(cells(original, 'Open'));
		const before = document.serialize();
		expect(reason(() => sheet.refreshPivotTable('Open'))).toBe('pivot-cube-needs-cells');
		expect(reason(() => sheet.refreshPivotTable('Open', { cube: { cells: [] } }))).toBe('invalid-pivot-cube');
		expect(reason(() => sheet.refreshPivotTable('Open', { cube: { cells: [{ values: { Units: 1 } }] } }))).toBe('pivot-cube-needs-members');
		expect(reason(() => sheet.refreshPivotTable('Open', { cube: { cells: [{ at: { [GEO]: 'West', [ITEM]: 'Tea' }, values: { Units: 1 } }] } }))).toBe('pivot-cube-needs-member-names');
		expect(reason(() => sheet.updatePivotTable('Open', { rows: ['[Place].[Street]'], cube: open }))).toBe('pivot-field-not-found');
		const other = document.sheets[position('Closed')]!;
		expect(reason(() => other.updatePivotTable('Closed', { rows: [GEO], cube: { cells: results([[GEO], [YEAR]], () => true) } }))).toBe('pivot-cube-needs-levels');
		// Excel cannot close a member in front of a hierarchy with several levels.
		const shut = results([[YEAR, GEO]], () => true).filter(({ at }) => !(at![GEO] && (at![YEAR] as { caption: string }[] | undefined)?.[0]!.caption === '2020'));
		const levels = { [GEO]: STEPS.map((name) => ({ name, caption: name })) };
		expect(reason(() => other.updatePivotTable('Closed', { rows: [YEAR, GEO], columns: [], cube: { cells: shut, levels } }))).toBe('pivot-cube-cannot-close-member');
		expect(document.serialize()).toEqual(before);
	});

	describe('with filters, sorts and conditional formats', () => {
		const ruled = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-cube-rules.xls', import.meta.url)));
		const known = parseXls(ruled).workbook;
		const at = (name: string): number => known.sheets.findIndex((sheet) => sheet.name === name);
		const look = (workbook: XlsWorkbook, name: string) => {
			const sheet = workbook.sheets[at(name)]!;
			return {
				cells: sheet.cells.map(({ row, col, value, xf }) => `${String(row).padStart(3)},${col} ${JSON.stringify(value)} ${workbook.xfs[xf]!.numFmt}`).sort(),
				formats: (sheet.conditionalFormats ?? []).map(({ ranges, rules }) => ({ ranges, rules: rules.map(({ type, formula1 }) => [type, formula1]) })),
			};
		};
		const total = (sales: readonly Sale[]): number => sales.reduce((sum, sale) => sum + sale.units, 0);
		/** The sales of the city of each region that sold most. */
		const best = (year: string): Sale[] => {
			const units = (name: string): number => total(of(year).filter(({ city }) => city === name));
			return of(year).filter((sale) => of(year).every((other) => other.region !== sale.region || units(other.city) <= units(sale.city)));
		};
		const plain = SALES.filter(({ item }) => !item.startsWith('S'));
		const labelled = plain.filter(({ region }) => total(plain.filter((sale) => sale.region === region)) > 250);

		it('refreshes them as Excel did, from the results that the filters leave', () => {
			const document = parseXls(ruled);
			document.sheets[at('Best')]!.refreshPivotTable('Best', { cube: { cells: results([[GEO], [ITEM]], () => true, best('2020')) } });
			document.sheets[at('Label')]!.refreshPivotTable('Label', { cube: { cells: results([[ITEM], [REGION]], () => true, labelled) } });
			expect(look(known, 'Best').formats).toHaveLength(1);
			for (const name of ['Best', 'Label']) expect(look(document.workbook, name), name).toEqual(look(known, name));
			const saved = document.serialize();
			checkXlsPointers(saved);
			// The filters stay for the next refresh. The column to sort by is the fourth item, which 2021 does not have: Excel drops that sort.
			const again = parseXls(saved);
			again.sheets[at('Best')]!.refreshPivotTable('Best', { cube: { cells: results([[GEO], [ITEM]], () => true, best('2021')), pages: { [YEAR]: { name: `${YEAR}.&[2021]`, caption: '2021' } } } });
			expect(look(again.workbook, 'Best')).toEqual(look(known, 'Best after'));
		});

		it('goes on to sort by the column at the same place when the page changes', () => {
			const document = parseXls(ruled);
			const sheet = document.sheets[at('Best')]!;
			// Without the first item and with a new last one, the fourth place is that of the new one.
			const without = best('2020').filter(({ item }) => item !== 'Milk');
			const sales = [...without, ...without.filter(({ region, item }) => item === 'Tea' && region !== 'North').map((sale) => ({ ...sale, item: 'Zinc', units: sale.region === 'South' ? 900 : 1 }))];
			const regions = (): unknown[] => document.workbook.sheets[at('Best')]!.cells.filter(({ col, value }) => col === 1 && ['North', 'South', 'East'].includes(String(value))).map(({ value }) => value);
			expect(regions()).toEqual(['North', 'South', 'East']);
			sheet.refreshPivotTable('Best', { cube: { cells: results([[GEO], [ITEM]], () => true, sales) } });
			expect(regions()).toEqual(['South', 'East', 'North']);
			checkXlsPointers(document.serialize());
		});

		it('keeps them when another hierarchy joins the table', () => {
			const document = parseXls(ruled);
			document.sheets[at('Label')]!.updatePivotTable('Label', { columns: [REGION, YEAR], cube: { cells: results([[ITEM], [REGION, YEAR]], () => true, labelled) } });
			expect(look(document.workbook, 'Label')).toEqual(look(known, 'Label after'));
		});

		it('shows an empty table when a filter leaves nothing', () => {
			const document = parseXls(ruled);
			const sheet = document.sheets[at('Label')]!;
			sheet.refreshPivotTable('Label', { cube: { cells: [] } });
			expect(document.workbook.sheets[at('Label')]!.cells.map(({ value }) => value).filter((value) => value !== null)).toEqual(['Units', 'Column Labels', 'Row Labels']);
			// An empty table has no cells that would tell the number format.
			sheet.refreshPivotTable('Label', { cube: { cells: results([[ITEM], [REGION]], () => true, labelled), formats: { '[Measures].[Units]': '#,##0' } } });
			expect(look(document.workbook, 'Label')).toEqual(look(known, 'Label'));
		});

		it('sorts and filters by settings of the caller', () => {
			const document = parseXls(input);
			const sheet = document.sheets[position('Open')]!;
			const items = (): unknown[] => document.workbook.sheets[position('Open')]!.cells.filter(({ row, value }) => row === 8 && typeof value === 'string').map(({ value }) => value);
			sheet.updatePivotTable('Open', { fields: { '[Goods].[Item].[Item]': { sort: { order: 'descending', by: 'Units', at: { '[Place].[Geo].[Region Level]': 'East' } } } }, cube: open });
			const riga = (item: string): number => total(of('2020').filter((sale) => sale.city === 'Riga' && sale.item === item));
			const sorted = ['Milk', 'Rice', 'Salt', 'Tea'].sort((a, b) => riga(b) - riga(a));
			expect(items()).toEqual(['Row Labels', ...sorted, 'Grand Total']);
			sheet.refreshPivotTable('Open', { cube: open });
			expect(items()).toEqual(['Row Labels', ...sorted, 'Grand Total']);
			const two = of('2020').filter(({ item }) => sorted.slice(0, 2).includes(item));
			const top = (count: number | null) => ({ fields: { '[Goods].[Item].[Item]': { top: count === null ? null : { count, by: 'Units' } } } });
			sheet.updatePivotTable('Open', { ...top(2), cube: { cells: results([[GEO], [ITEM]], () => true, two) } });
			expect(items()).toEqual(['Row Labels', ...sorted.slice(0, 2), 'Grand Total']);
			// Only a filter can leave nothing.
			sheet.refreshPivotTable('Open', { cube: { cells: [] } });
			checkXlsPointers(document.serialize());
			sheet.updatePivotTable('Open', { ...top(null), cube: open });
			expect(items()).toEqual(['Row Labels', ...sorted, 'Grand Total']);
			expect(reason(() => sheet.refreshPivotTable('Open', { cube: { cells: [] } }))).toBe('invalid-pivot-cube');
		});
	});

	it('refuses damaged records of cubes or follows them, and never fails in another way', () => {
		const spots: number[] = [];
		for (let i = 0; i + 40 < input.length; i++) {
			const [op, high, size, , inner] = input.subarray(i, i + 5) as unknown as number[];
			if ((high === 8 && op! >= 0x0c && op! <= 0x0f && inner === op && input[i + 5] === 8) || (op === 0x64 && high === 8 && inner === 0x64 && [2, 4, 9].includes(input[i + 8]!)) || (op === 0xc7 && high === 0 && size! > 20)) spots.push(i);
		}
		expect(spots.length).toBeGreaterThan(100);
		let seed = 23;
		const random = (below: number): number => (seed = (seed * 48271) % 2147483647) % below;
		const outcome = { refused: 0, done: 0 };
		for (let run = 0; run < 150; run++) {
			const bytes = new Uint8Array(input);
			const spot = spots[random(spots.length)]!;
			bytes[spot + 4 + random(2 + bytes[spot + 2]!)] = random(256);
			const document = parseXls(bytes);
			for (const [name, cube] of [['Open', open], ['Closed', closed]] as const)
				if (reason(() => document.sheets[position(name)]!.refreshPivotTable(name, { cube }))) outcome.refused++;
				else outcome.done++;
		}
		expect(outcome.refused).toBeGreaterThan(20);
		expect(outcome.done).toBeGreaterThan(50);
	}, 60_000);
});
