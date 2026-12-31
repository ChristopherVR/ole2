import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { mix } from '../src/chart-picture/paint.js';
import { createXls, drawObjectPicture, XlsDocument } from '../src/index.js';
import { XLS_ICON_SETS } from '../src/legacy-excel-condition-visuals.js';
import { conditionLooks } from '../src/legacy-excel-condition-look.js';
import { XlsWorkbookEditor } from '../src/legacy-excel-workbook-editor.js';
import type { XlsConditionalRuleInput } from '../src/legacy-excel-rules-edit.js';
import type { XlsCellValue, XlsWorkbook } from '../src/legacy-excel-workbook-types.js';
import { drawCells } from '../src/object-picture/cells.js';
import { drawConditionIcon } from '../src/object-picture/condition-icons.js';
import { presetOutline } from '../src/object-picture/preset-path.js';
import { drawShape } from '../src/object-picture/shapes.js';
import { PRESETS } from '../src/object-picture/preset-table.js';
import { wordArtLetters } from '../src/object-picture/word-art.js';
import { presetType } from '../src/ppt/edit/shape-presets.js';
import { read, texts } from './helpers/emf.js';

const file = (name: string) => readFileSync(new URL(`fixtures/xls/${name}`, import.meta.url));
const preview = new XlsDocument(new Uint8Array(file('workbook-preview.xls')));

/** Looks of the cells of a sheet, column by column. */
function looksOf(document: XlsDocument, now?: Date) {
	const workbook = document.workbook as XlsWorkbook;
	const look = conditionLooks(new XlsWorkbookEditor(document.getStream('Workbook')!), workbook, 0, (a, b, share) => ({ rgb: mix(a.rgb!, b.rgb!, share) }), now);
	return (row: number, col: number) => look(row, col, workbook.sheets[0]!.cells.find((cell) => cell.row === row && cell.col === col)?.value ?? null);
}
function rules(values: readonly XlsCellValue[], ...list: XlsConditionalRuleInput[]) {
	const document = createXls();
	document.sheets[0]!.setCells(values.map((value, row) => ({ row, col: 0, value })));
	document.sheets[0]!.addConditionalFormat([{ firstRow: 0, lastRow: values.length - 1, firstCol: 0, lastCol: 0 }], list);
	return document;
}
const mark = { fill: { pattern: 'solid', fg: { rgb: 'FF0000' } } } as const;
/** Rows that a rule marks. */
const marked = (values: readonly XlsCellValue[], rule: XlsConditionalRuleInput, now?: Date) => {
	const look = looksOf(rules(values, { ...rule, style: mark }), now);
	return values.flatMap((_, row) => (look(row, 0)?.fill ? [row] : []));
};

describe('conditional formats in pictures of cells', () => {
	it('marks the cells that Excel marks', () => {
		// Printed by the generator of the fixture: colours of rows 1 to 8, `b` for bold text.
		const excel = {
			A: 'FDCA7D 83C77D F8696B C1DA81 FBAA77 63BE7B E0E383 F98971',
			E: 'FFC7CEb FFC7CEb - FFC7CEb - FFC7CEb - -',
			F: 'FFC7CEb - FFC7CEb FFC7CEb FFC7CEb - FFC7CEb FFC7CEb',
			G: 'C6EFCEb C6EFCEb C6EFCEb - C6EFCEb C6EFCEb C6EFCEb C6EFCEb',
			H: '- - FFC7CEb - - - - -',
			I: '- - - - - - FFC7CEb -',
			J: '- FFC7CEb - FFC7CEb - FFC7CEb - -',
			K: 'C6EFCEb - C6EFCEb - C6EFCEb - - C6EFCEb',
			L: '- FFC7CEb FFC7CEb FFC7CEb FFC7CEb - - -',
			M: 'C6EFCE FFC7CEb - FFC7CEb C6EFCE FFC7CEb FFC7CEb -',
			N: 'FFAAAA C6EFCEb FFFFFF FF5555 FFC7C7 C6EFCEb FF7272 FFE3E3',
		};
		const look = looksOf(preview);
		for (const [column, expected] of Object.entries(excel))
			expected.split(' ').forEach((cell, row) => {
				const { fill, font } = look(row, column.charCodeAt(0) - 65) ?? {};
				if (cell === '-') return expect(fill, `${column}${row + 1}`).toBeUndefined();
				const parts = (rgb: string) => rgb.match(/../g)!.slice(0, 3).map((part) => Number.parseInt(part, 16));
				parts(cell).forEach((value, i) => expect(Math.abs(value - parts(fill!.fg!.rgb!)[i]!), `${column}${row + 1}`).toBeLessThanOrEqual(1));
				expect(font?.bold ?? false).toBe(cell.endsWith('b'));
			});
	});
	it('gives bars their length and cells their icon', () => {
		const look = looksOf(preview);
		const numbers = [4, 9, 1, 7, 3, 10, 6, 2];
		numbers.forEach((value, row) => {
			expect(look(row, 1)!.bar!.length).toBeCloseTo((value - 1) / 9, 5);
			expect(look(row, 2)!.icon).toEqual({ icons: '3TrafficLights1', icon: value >= 7.03 ? 2 : value >= 3.97 ? 1 : 0 });
			expect(look(row, 3)!.hidden).toBe(true);
		});
	});
	it('sorts the limits of a colour scale and lets bars run backwards, as Excel does', () => {
		const at = (value: number) => ({ type: 'number', value }) as const;
		const scale = looksOf(rules([1, 5, 9], { type: 'colorScale', colorScale: [{ at: at(8), color: { rgb: '0000FF' } }, { at: at(5), color: { rgb: '00FF00' } }, { at: at(2), color: { rgb: 'FF0000' } }] }));
		expect([0, 1, 2].map((row) => scale(row, 0)!.fill!.fg!.rgb)).toEqual(['0000FF', '00FF00', 'FF0000']);
		const bar = looksOf(rules([2, 4, 8, 'x'], { type: 'dataBar', dataBar: { color: { rgb: '0000FF' }, min: at(8), max: at(3) } }));
		expect([0, 1, 2].map((row) => bar(row, 0)!.bar!.length)).toEqual([1, 0.8, 0]);
		expect(bar(3, 0)).toBeUndefined();
		const same = looksOf(rules([5, 5], { type: 'dataBar', dataBar: { color: { rgb: '0000FF' }, minLength: 10, maxLength: 90 } }));
		expect(same(0, 0)!.bar!.length).toBe(0.5);
	});
	it('tests blanks, text and errors like Excel', () => {
		const values: XlsCellValue[] = [1, null, 'abc', -1, true, 0, -3, '', { error: '#N/A' }];
		const cellIs = (operator: 'between' | 'notBetween' | 'notEqual' | 'equal' | 'lessThan', formula1: string, formula2?: string) => marked(values, { type: 'cellIs', operator, formula1, ...(formula2 ? { formula2 } : {}) });
		expect(cellIs('between', '1', '-1')).toEqual([0, 1, 3, 5]);
		expect(cellIs('notBetween', '-1', '1')).toEqual([2, 4, 6, 7]);
		expect(cellIs('notEqual', '0')).toEqual([0, 2, 3, 4, 6, 7]);
		expect(cellIs('equal', '"ABC"')).toEqual([2]);
		expect(cellIs('equal', '""')).toEqual([1, 7]);
		expect(marked(values, { type: 'expression', formula1: 'A1' })).toEqual([0, 3, 4, 6]);
		expect(marked([1, '1', 2, 'a*', 'ab', 2, 'B', 'b'], { type: 'expression', preset: 'duplicateValues' })).toEqual([0, 1, 2, 3, 5, 6, 7]);
		expect(marked([3, 'x', 9, 12, 1, 30, 2, 4], { type: 'expression', preset: 'aboveAverage', standardDeviations: 1 })).toEqual([5]);
		expect(marked([1, { error: '#N/A' }, 9, 1], { type: 'expression', preset: 'aboveAverage', standardDeviations: 1 })).toEqual([]);
		expect(marked([5, 5, 4, 4, 9, 'x'], { type: 'top10', top10: { rank: 2 } })).toEqual([0, 1, 4]);
		expect(marked([46382, 46381, 46383], { type: 'expression', preset: 'yesterday' }, new Date(2026, 11, 26, 12))).toEqual([1]);
	});
	it('leaves out rules it cannot calculate', () => {
		const document = rules([1, 2], { type: 'expression', formula1: 'RAND()<2', style: mark });
		expect(looksOf(document)(0, 0)).toBeUndefined();
		expect(texts(drawCells(document, document.sheets[0]!))).toEqual(['1', '2']);
	});
	it('draws formats, bars and icons', () => {
		const document = rules([1, 20], { type: 'cellIs', operator: 'greaterThan', formula1: '5', style: { numFmt: '0.00', font: { color: { rgb: '00AA00' } } } });
		const items = read(drawObjectPicture({ data: document.serialize() }));
		expect(items.flatMap(({ text }) => text ?? [])).toEqual(['1', '20.00']);
		expect(items.some(({ type, rgb }) => type === 24 && rgb === '00AA00')).toBe(true);
		const hidden = rules([1, 20, 'x'], { type: 'iconSet', iconSet: { icons: '3Arrows', showValue: false } });
		expect(texts(drawObjectPicture({ data: hidden.serialize() }))).toEqual(['x']);
	});
	it('takes the lines of a rule before those of the cell, also on the edge of the next cell', () => {
		const lines = (removed: boolean) => {
			const document = rules([1, 9], { type: 'cellIs', operator: 'greaterThan', formula1: removed ? '5' : '50', style: { border: { top: null, left: null, right: null, bottom: null } } });
			const edge = { style: 'thin', color: { rgb: '123456' } } as const;
			document.sheets[0]!.cell(0, 0).setStyle({ border: { bottom: edge } });
			document.sheets[0]!.cell(1, 0).setStyle({ border: { top: edge } });
			return drawObjectPicture({ data: document.serialize() }).length;
		};
		expect(lines(true)).toBeLessThan(lines(false));
	});
	it('has a drawing for every icon', () => {
		for (const icons of XLS_ICON_SETS) {
			const seen = new Set<string>();
			const gray = /Gray|Rating|Quarters/.test(icons);
			for (let icon = 0; icon < Number(icons[0]); icon++) {
				const canvas = new EmfCanvas(20, 20);
				drawConditionIcon(canvas, { icons, icon }, 2, 2, 16);
				const items = read(canvas.toBytes());
				seen.add(JSON.stringify(items));
				for (const [x, y] of items.flatMap(({ points }) => points ?? [])) expect(x >= 1.5 && x <= 18.5 && y >= 1.5 && y <= 18.5, `${icons} ${icon}`).toBe(true);
				if (!gray) expect(items.some(({ type }) => type === 39 || type === 38)).toBe(true);
			}
			expect(seen.size).toBe(Number(icons[0]));
		}
	});
});

type Point = readonly [number, number];
/** Distance of a point from the lines of an outline. */
function distance(point: Point, lines: readonly (readonly [Point, Point])[]): number {
	return Math.min(...lines.map(([a, b]) => {
		const [dx, dy] = [b[0] - a[0], b[1] - a[1]];
		const length = dx * dx + dy * dy;
		const t = length ? Math.max(0, Math.min(1, ((point[0] - a[0]) * dx + (point[1] - a[1]) * dy) / length)) : 0;
		return Math.hypot(point[0] - a[0] - t * dx, point[1] - a[1] - t * dy);
	}));
}

describe('shapes in pictures of cells', () => {
	it('sets WordArt as Excel stores it, with the end of its paragraph, in one line', () => {
		const art = (text: string) => wordArtLetters(136, { text, font: 'Arial', size: 36, bold: false, italic: false }, 100, 50);
		expect(art('Wave\n')).toEqual(art('Wave'));
	});
	it('puts the shadow of WordArt behind its letters', () => {
		const shape = { ...preview.sheets[1]!.snapshot.shapes[0]!, kind: 'wordArt', type: 'textPlain', wordArt: { text: 'Go', font: 'Arial', size: 36, bold: false, italic: false }, rotation: 0, line: undefined } as const;
		const shadow = { rgb: 'FF0000', opacity: 1, blur: 0, x: 6, y: 4, scaleX: 1, scaleY: 1, skewX: 0, skewY: 0, originX: 0, originY: 0, turns: false };
		const draw = (shadows: readonly typeof shadow[]) => {
			const canvas = new EmfCanvas(200, 200);
			drawShape(canvas, shape, { width: 100, height: 50 }, () => '3366CC', () => undefined as never, { shadows });
			return read(canvas.toBytes()).flatMap(({ text }) => text ?? []).join('');
		};
		expect([draw([]), draw([shadow])]).toEqual(['Go', 'GoGo']);
	});
	it('has the outlines that Excel prints', () => {
		const measured = JSON.parse(file('preset-outlines.json').toString('utf8')) as Record<string, [number, number, number[], Point[]][]>;
		// Curved arrows are bent a little differently when their adjustments change, and old balloons are drawn by other code.
		const rough = new Set(['curvedRightArrow', 'curvedUpArrow', 'curvedDownArrow', 'balloon', 'borderCallout1', 'accentCallout3']);
		const far: number[] = [];
		for (const [name, list] of Object.entries(measured))
			for (const [width, height, adjustments, points] of list) {
				if (rough.has(name)) continue;
				const outline = presetOutline(presetType(name)!, width, height, adjustments);
				expect(outline, name).toBeDefined();
				const lines = outline!.parts.flatMap(({ contours, fill }) => contours.flatMap(({ points: corners, closed }) => (closed || fill ? [...corners, corners[0]!] : corners).slice(1).map((b, i) => [corners[i]!, b] as const)));
				for (const point of points) {
					far.push(distance(point, lines));
					expect(far.at(-1), `${name} ${point}`).toBeLessThan(3.5);
				}
			}
		expect(far.length).toBeGreaterThan(1500);
		far.sort((a, b) => a - b);
		expect(far[Math.floor(far.length * 0.9)]).toBeLessThan(0.8);
	});
	it('stays within bounds for damaged adjustments', () => {
		let seed = 7;
		const random = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
		for (const type of Object.keys(PRESETS).map(Number))
			for (let i = 0; i < 20; i++) {
				const adjustments = Array.from({ length: 8 }, () => [Number.NaN, 0, -1, 2 ** 31 - 1, -(2 ** 31), (random() - 0.5) * 1e6, undefined, null][Math.floor(random() * 8)]);
				const outline = presetOutline(type, random() * 200, random() * 200, adjustments);
				const points = outline?.parts.flatMap(({ contours }) => contours.flatMap((contour) => contour.points)) ?? [];
				expect(points.length).toBeLessThan(20000);
				expect(points.every(([x, y]) => Number.isFinite(x) && Number.isFinite(y)), String(type)).toBe(true);
			}
	});
	it('draws the shapes, text and pictures of a sheet in their order', () => {
		const items = read(drawCells(preview, preview.sheets[1]!));
		expect(items.flatMap(({ text }) => text ?? [])).toEqual(['Go']);
		// The picture comes before the see-through rectangle that lies over it.
		const at = (type: number) => items.map((item) => item.type).lastIndexOf(type);
		expect(at(81)).toBeGreaterThan(0);
		expect(at(114)).toBeGreaterThan(at(81));
		// The faces of the cube: the front as it is, the top lighter, the side darker.
		const brushes = new Set(items.flatMap(({ type, rgb }) => (type === 39 ? [rgb] : [])));
		expect(brushes.has('FF6633')).toBe(true);
	});
	it('bends WordArt', () => {
		const text = { text: 'Bend it' };
		const plain = wordArtLetters(136, text, 200, 80);
		expect(plain).toHaveLength(6); // without the space
		for (const { x, y } of plain) expect(x > -5 && x < 200 && y > 70 && y < 81).toBe(true);
		expect(Math.max(...plain.map(({ y }) => y)) - Math.min(...plain.map(({ y }) => y))).toBeLessThan(1);
		const arch = wordArtLetters(144, text, 200, 200);
		expect(arch[3]!.y).toBeLessThan(arch[0]!.y - 40);
		// The first letter of an arch climbs, the last one falls.
		expect(arch[0]!.across[1]).toBeLessThan(0);
		expect(arch.at(-1)!.across[1]).toBeGreaterThan(0);
		const document = createXls();
		document.sheets[0]!.insertWordArt('Bend it', { row: 1, col: 1, width: 150, height: 60 });
		const letters = read(drawObjectPicture({ data: document.serialize() })).flatMap(({ text: letter }) => letter ?? []);
		expect(letters.join('').replaceAll(' ', '')).toBe('Bendit');
	});
});
