/** The styles that every drawing has: the values that Visio gives them, and the constant formulas
 * by which `No Style` sets each cell. The other styles only store what they change. */
import { vsdCellLayout } from './vsd-cells.js';
import { encodeVsdNameEntries } from './vsd-edit.js';
import { f64, joinBytes, u32, vsdChunk, vsdFormula, vsdFormulaCode, vsdList } from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';

type Constants = readonly (readonly [cell: number, value: Uint8Array])[];
/** Type, stored values and own formulas of a record. */
type Preset = readonly [type: number, values: Uint8Array, constants?: Constants];

const NONE = 0xffffffff;
const whole = vsdFormulaCode.whole;
const flag = (value: 0 | 1): Uint8Array => Uint8Array.of(0x61, value);
const bytes = (...values: readonly number[]): Uint8Array => Uint8Array.from(values);
const zeros = (length: number): Uint8Array<ArrayBuffer> => new Uint8Array(length);
/** A value with its unit, which looks the same in a record and in a formula. */
const of = (unit: number, value: number): Uint8Array => joinBytes([bytes(unit), f64(value)]);
const POINTS = 0x30;
const PAGE_LENGTH = 0x3f;
const DRAWING_LENGTH = 0x40;
const PLAIN = 0x20;
const PERCENT = 0x21;
const HAIRLINE = 0x32;
const EMPTY_TEXT = bytes(0x60, 0, 0, 0);

/** The same constant for several cells in a row. */
const each = (first: number, last: number, value: Uint8Array): Constants =>
	Array.from({ length: last - first + 1 }, (_, i) => [first + i, value] as const);
const list = (first: number, ...values: readonly Uint8Array[]): Constants =>
	values.map((value, i) => [first + i, value] as const);

const TEXT_SIZE = 1 / 6;
const LONGEST_LINE = 4294967295;

const margin = (unit: number, value = 0): readonly Uint8Array[] => Array.from({ length: 4 }, () => of(unit, value));

const line = (weight: Uint8Array, colour: Uint8Array, pattern: number): Uint8Array =>
	joinBytes([weight, colour, bytes(pattern), of(DRAWING_LENGTH, 0), bytes(2, 0, 0, 0, 2, 0)]);
const fill = (pattern: number): Uint8Array =>
	joinBytes([
		bytes(1, 0xff, 0xff, 0xff, 0, 0, 0, 0, 0, 0, pattern, 0, 0, 0, 0, 0),
		bytes(1, 0xff, 0xff, 0xff, 0, 0, 0),
		of(PAGE_LENGTH, 0),
		of(PAGE_LENGTH, 0),
		of(0x50, 0),
		f64(1),
	]);
const text = (align: number, margins = margin(PAGE_LENGTH)): Uint8Array =>
	joinBytes([
		...margins,
		bytes(align, 0, 0, 0, 0, 0),
		of(PAGE_LENGTH, 0.5),
		of(PLAIN, LONGEST_LINE),
		zeros(27),
	]);
/** A text that is not set is told from one that is inherited. */
const UNSET = 0xfffffffd;
const INHERITED = 0xfffffffc;
const paragraph = (alignment: number, bullet: number): Uint8Array =>
	joinBytes([
		zeros(4),
		of(PAGE_LENGTH, 0),
		of(PAGE_LENGTH, 0),
		of(PAGE_LENGTH, 0),
		of(PERCENT, -1.2),
		of(POINTS, 0),
		of(POINTS, 0),
		bytes(alignment, 0),
		u32(bullet),
		zeros(3),
		of(PERCENT, -1),
		of(PAGE_LENGTH, 0),
		zeros(33),
	]);
const character = (font: number, colour: Uint8Array, size: number): Uint8Array =>
	joinBytes([
		zeros(4),
		bytes(font, 0),
		colour,
		zeros(3),
		bytes(0x10, 0x27, 0),
		of(POINTS, size),
		zeros(16),
		of(PERCENT, -1),
		of(POINTS, 0),
		zeros(9),
		bytes(9, 4),
		zeros(8),
	]);

const BLACK = bytes(0, 0, 0, 0, 0);
const WEIGHT = of(POINTS, 0.75 / 72);
/** The grey in which guides are drawn; its position in the colour table of a new drawing is 24. */
const GUIDE_GREY = bytes(0x18, 0x7f, 0x7f, 0x7f, 0);

function noStyle(font: number): readonly Preset[] {
	const length = (value: number): Uint8Array => of(DRAWING_LENGTH, value);
	const event = EMPTY_TEXT;
	return [
		[0x85, line(WEIGHT, BLACK, 1), list(0, WEIGHT, whole(0), whole(1), length(0), whole(2), whole(0), whole(0), whole(0), whole(2), of(PERCENT, 0), whole(0))],
		[
			0x86,
			fill(1),
			[
				...list(0, whole(1), whole(0), whole(1), whole(0), whole(1), whole(0)),
				...each(6, 9, of(PERCENT, 0)),
				...list(10, whole(0), of(PAGE_LENGTH, 0), of(PAGE_LENGTH, 0), of(0x50, 0), of(PERCENT, 1), of(POINTS, 0)),
			],
		],
		[
			0x87,
			text(1),
			[
				...list(0, ...margin(PAGE_LENGTH), whole(1), whole(0), of(PAGE_LENGTH, 0.5), of(PLAIN, LONGEST_LINE)),
				...list(8, whole(0), whole(0), whole(0), of(PERCENT, 0)),
			],
		],
		[0xa0, zeros(20), each(0, 24, whole(0))],
		[
			0xa4,
			joinBytes([zeros(12), u32(UNSET), bytes(0, 0, 9, 4), u32(UNSET), f64(1), zeros(8)]),
			[
				...each(0, 7, flag(0)),
				...each(8, 10, whole(0)),
				...each(13, 15, whole(0)),
				[16, event],
				...each(17, 24, flag(0)),
				...list(25, whole(0), whole(0x409), event, of(PERCENT, 1)),
			],
		],
		[0x84, joinBytes([zeros(12), bytes(1, 0, 0)])],
		[0xa3, joinBytes([u32(UNSET, UNSET, UNSET, UNSET), zeros(12)]), each(0, 3, event)],
		[0xa7, u32(UNSET), each(0, 0, event)],
		[
			0xb7,
			joinBytes([bytes(PLAIN, PLAIN), ...Array.from({ length: 4 }, () => length(0)), bytes(8, 8), ...Array.from({ length: 4 }, () => length(0))]),
			[...each(0, 1, whole(0x20)), ...each(2, 5, length(0)), ...each(6, 7, whole(8)), ...each(8, 11, length(0))],
		],
		[
			0xbd,
			joinBytes([f64(1), bytes(0x88, 0x13, 0x88, 0x13), zeros(28), bytes(1)]),
			[...list(0, whole(1), of(PERCENT, 0.5), of(PERCENT, 0.5)), ...each(3, 7, of(PERCENT, 0)), [8, whole(0)]],
		],
		[0xbe, joinBytes([bytes(1, 2, 6), zeros(17)]), list(0, whole(1), whole(2), flag(0), flag(1), flag(1), flag(0))],
		[0xbf, zeros(31), [...each(0, 7, flag(0)), ...each(8, 22, whole(0))]],
		[
			0xc0,
			joinBytes([
				bytes(0, 0, 0, 0, 0, 1, 0, 0, 0),
				...[0.125, 0.125, 0.25, 0.25, 0.375, 0.375, 0.125, 0.125].map(length),
				f64(0.66666666666667, 0.66666666666667),
				zeros(40),
			]),
			[
				...each(0, 7, flag(0)),
				...each(8, 11, whole(0)),
				[12, whole(1)],
				...each(13, 15, whole(0)),
				...list(16, ...[0.125, 0.125, 0.25, 0.25, 0.375, 0.375, 0.125, 0.125].map(length)),
				...each(24, 25, of(PLAIN, 0.66666666666667)),
				...each(26, 30, whole(0)),
			],
		],
		[
			0xc8,
			joinBytes([...margin(PAGE_LENGTH, 0.25), f64(1, 1), bytes(1, 0, 1, 0, 0, 1, 1, 0, 7), zeros(7)]),
			[
				...each(0, 3, of(PAGE_LENGTH, 0.25)),
				...each(4, 5, of(PERCENT, 1)),
				...each(6, 7, whole(1)),
				...each(8, 11, flag(0)),
				...list(16, whole(1), whole(1), whole(7)),
			],
		],
		[
			0x92,
			joinBytes([...margin(PAGE_LENGTH), of(0x49, 0), of(0x49, 0), zeros(23), of(0x50, 0), zeros(41)]),
		],
		[
			0x94,
			character(font, BLACK, TEXT_SIZE),
			[
				[0, whole(font)],
				...each(1, 4, whole(0)),
				...list(5, of(PERCENT, 1), whole(0), of(POINTS, TEXT_SIZE)),
				...each(8, 15, flag(0)),
				...list(16, of(POINTS, 0), of(PERCENT, 0)),
				...each(51, 53, whole(0)),
				...list(54, of(PERCENT, -1)),
				[57, whole(0x409)],
			],
		],
		[
			0x95,
			paragraph(1, UNSET),
			[
				...list(0, of(PAGE_LENGTH, 0), of(PAGE_LENGTH, 0), of(PAGE_LENGTH, 0), of(PERCENT, -1.2), of(POINTS, 0), of(POINTS, 0)),
				...list(6, whole(1), whole(0), event, whole(0), whole(0), of(PERCENT, -1), of(PAGE_LENGTH, 0), whole(0)),
			],
		],
		[0x88, zeros(5), each(0, 0, whole(0))],
	];
}

/** Lists of their own: characters, paragraphs and tab stops. */
const LISTS: Readonly<Record<number, number>> = { 0x94: 0x69, 0x95: 0x6a, 0x88: 0x6b };
const PROPERTIES: Preset = [0x93, bytes(1, 1, 1, 0, 1), list(0, whole(1), whole(1), whole(1), flag(0))];

function record([type, values, constants = []]: Preset, id: number): Uint8Array {
	const { flag: at, maskBytes } = vsdCellLayout(type)!;
	if (values.length !== at) throw new RangeError(`style record ${type.toString(16)}: ${values.length}`);
	const state = [0x93, 0x84, 0xbd, 0x92].includes(type) ? 0 : 1;
	return newVsdRecord(
		type,
		id,
		joinBytes([values, bytes(state), zeros(maskBytes), ...constants.map(([cell, value]) => vsdFormula(cell, value))]),
	);
}

function style(id: number, basedOn: number, presets: readonly Preset[]): Uint8Array {
	const own = [PROPERTIES, ...presets.filter(([type]) => !LISTS[type])];
	const lists = presets.filter(([type]) => LISTS[type]);
	const head = zeros(0x44);
	head.fill(0xff, 2, 26);
	// Fill, line and text style; each has room for a master next to it.
	if (id) head.set(u32(basedOn, NONE, basedOn, NONE, basedOn), 26);
	else head.fill(0xff, 0, 46).set([0xfe]);
	return joinBytes([
		vsdList(0x4a, id, 1, [], lists.length + 1, 0x50, head),
		vsdList(0x68, 0, 2, own.map((_, i) => i)),
		...own.map((preset, i) => record(preset, i)),
		...lists.flatMap((preset, i) => [vsdList(LISTS[preset[0]]!, i + 1, 2, [0]), record(preset, 0)]),
	]);
}

export const GUIDE_STYLE = 4;

/** The block of styles: `No Style`, `Text Only`, `None`, `Normal` and `Guide`. */
export function buildVsdStyles(font: number, guideName: number): Uint8Array {
	const inset = 1 / 18;
	const normal = 3;
	const guideMargins = [...margin(HAIRLINE, inset).slice(0, 2), ...margin(PAGE_LENGTH).slice(0, 2)];
	return joinBytes([
		vsdList(0x1a, NONE, 0, [], GUIDE_STYLE + 1, 0, zeros(28)),
		style(0, NONE, noStyle(font)),
		style(1, normal, [
			[0x85, line(WEIGHT, BLACK, 1)],
			[0x86, fill(1)],
			[0x87, text(0), list(0, ...margin(PAGE_LENGTH), whole(0), whole(0))],
			[0x95, paragraph(0, INHERITED), each(6, 6, whole(0))],
		]),
		style(2, normal, [
			[0x85, line(WEIGHT, BLACK, 0), each(2, 2, whole(0))],
			[0x86, fill(0), each(2, 2, whole(0))],
		]),
		style(normal, 0, [
			[0x87, text(1, margin(HAIRLINE, inset)), list(0, ...margin(HAIRLINE, inset))],
		]),
		style(GUIDE_STYLE, normal, [
			[0x85, line(of(HAIRLINE, 0), GUIDE_GREY, 0x17), list(0, of(HAIRLINE, 0), whole(0x18), whole(0x17))],
			[0x86, fill(0), each(2, 2, whole(0))],
			[0x87, text(2, guideMargins), list(2, of(POINTS, 0), of(POINTS, 0), whole(2))],
			[0xa4, joinBytes([bytes(2), zeros(11), u32(INHERITED), bytes(0, 0, 9, 4), u32(INHERITED), f64(1), zeros(8)]), each(1, 1, flag(1))],
			[0xbf, joinBytes([bytes(7), zeros(30)]), each(0, 2, flag(1))],
			[0x94, character(font, bytes(4, 0, 0, 0xff, 0), 0.125), [[1, whole(4)], [7, of(POINTS, 0.125)]]],
		]),
		vsdChunk(0xc9, GUIDE_STYLE + 1, 1, encodeVsdNameEntries([{ name: guideName, universal: guideName, owner: GUIDE_STYLE, flag: 0 }])),
	]);
}
