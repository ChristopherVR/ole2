/** How each ShapeSheet cell of a binary Visio v11 record stores its current value.
 *
 * The places were found by giving every cell two values in Visio 16 and comparing the records. */
import { decodeVsdCurrency, encodeVsdCurrency, VSD_CURRENCY } from './vsd-formula-currency.js';
import { readVsdRecordCells, vsdCellLayout, type VsdCellBlock } from './vsd-cells.js';
import { dataView } from './vsd-chunks.js';
import type { VsdRgb } from './vsd-formula-color.js';
import { VSD_UNITS } from './vsd-formula-names.js';
import {
	fullTurn,
	numberOf,
	parseVsdNumberText,
	UNIT_ANGLE,
	UNIT_DRAWING,
	UNIT_NUMBER,
	UNIT_PERCENT,
	unsupported,
	VSD_FORMULA_ERRORS,
	vsdBoolean,
	VsdFormulaFailure,
	vsdNumber,
	type VsdFormulaValue,
} from './vsd-formula-value.js';
import { VsdError } from './vsd-reader.js';
import { f64, joinBytes, u32, vsdCellBlock } from './vsd-records.js';

/** Unit bytes that say "as the page shows it". */
const POINTS = 0x30;
const PAGE = 0x3f;
const PLAIN_LENGTH = 0x49;

export type VsdCellForm = { readonly at: number } & (
	| {
			/** A unit byte and a double. Results in another kind of unit get `unit`. */
			readonly kind: 'number';
			readonly unit: number;
			readonly percent?: boolean;
			/** Angles are kept within one turn. */
			readonly turn?: boolean;
	  }
	| { readonly kind: 'share' | 'double' | 'twips' | 'word' | 'byte' | 'flag' | 'alpha' | 'text' | 'any' }
	/** `shift` is 1 where 0 stands for no colour. */
	| { readonly kind: 'color'; readonly shift: number }
	| { readonly kind: 'bit'; readonly bit: number }
	/** The cell has a formula only. */
	| { readonly kind: 'none' }
);

type Forms = Readonly<Record<number, VsdCellForm>>;

const at =
	(kind: 'share' | 'double' | 'twips' | 'word' | 'byte' | 'flag' | 'alpha' | 'text' | 'any') =>
	(offset: number): VsdCellForm => ({ kind, at: offset });
const share = at('share');
const double = at('double');
const word = at('word');
const byte = at('byte');
const flag = at('flag');
const alpha = at('alpha');
const text = at('text');
const any = at('any');
const none: VsdCellForm = { kind: 'none', at: 0 };
const color = (offset: number, shift = 0): VsdCellForm => ({ kind: 'color', at: offset, shift });
const number = (offset: number, unit = UNIT_DRAWING, percent = false): VsdCellForm => ({
	kind: 'number',
	at: offset,
	unit,
	...(percent ? { percent } : {}),
});
const turn = (offset: number): VsdCellForm => ({
	kind: 'number',
	at: offset,
	unit: UNIT_ANGLE,
	turn: true,
});
/** Cells `first` onward, one after the other. */
const run = (first: number, count: number, form: (index: number) => VsdCellForm): Forms =>
	Object.fromEntries(Array.from({ length: count }, (_, i) => [first + i, form(i)]));
const lengths = (count: number, offset = 0, unit = UNIT_DRAWING, first = 0): Forms =>
	run(first, count, (i) => number(offset + i * 9, unit));
const bits = (count: number, offset: number, first = 0): Forms =>
	run(first, count, (bit) => ({ kind: 'bit', at: offset, bit }));
const bytes = (count: number, offset: number, first = 0): Forms =>
	run(first, count, (i) => byte(offset + i));

const TRANSFORM: Forms = { ...lengths(6), 6: turn(54) };

const FORMS: Readonly<Record<number, Forms>> = {
	// Events hold formulas only.
	0x84: {},
	0x85: {
		0: number(0, POINTS),
		1: color(9),
		2: byte(14),
		3: number(15),
		...bytes(5, 24, 4),
		9: alpha(13),
		10: byte(29),
	},
	0x86: {
		0: color(0),
		1: color(5),
		2: byte(10),
		3: color(11),
		4: color(16),
		5: byte(21),
		6: alpha(4),
		7: alpha(9),
		8: alpha(15),
		9: alpha(20),
		10: byte(22),
		11: number(23, PAGE),
		12: number(32, PAGE),
		13: number(41, UNIT_ANGLE),
		14: double(50),
	},
	// Hyperlink: description, address, place in it, extra information, frame, switches, sort key.
	0xc4: {
		...run(0, 5, (i) => text(i * 4)),
		5: { kind: 'bit', at: 20, bit: 0 },
		7: { kind: 'bit', at: 20, bit: 2 },
		8: { kind: 'bit', at: 20, bit: 3 },
		15: text(34),
	},
	// Comment: place on the page, reviewer, number, date, text, language.
	0xc6: { ...lengths(2), 2: word(18), 3: word(22), 4: any(24), 5: text(33), 6: word(37) },
	0x87: {
		...lengths(4, 0, PAGE),
		4: byte(36),
		5: color(37, 1),
		6: number(42, PAGE),
		8: byte(60),
		9: byte(62),
		10: byte(63),
		11: alpha(41),
	},
	0x89: bits(4, 0),
	0x8a: lengths(2),
	0x8b: lengths(2),
	0x8c: lengths(3),
	0x8d: lengths(4),
	0x8f: lengths(6),
	0x90: { ...lengths(4), 4: number(36, UNIT_ANGLE), 5: number(45, UNIT_NUMBER) },
	0x92: {
		...lengths(4, 0, PAGE),
		...lengths(2, 36, PLAIN_LENGTH, 4),
		...bytes(4, 54, 6),
		34: byte(75),
		35: byte(76),
		36: number(77, UNIT_ANGLE),
		37: double(86),
		38: byte(94),
	},
	0x93: run(0, 4, flag),
	0x94: {
		0: word(4),
		1: color(6),
		2: byte(11),
		3: byte(12),
		4: byte(13),
		5: share(14),
		7: number(17, POINTS),
		...bits(8, 26, 8),
		16: { kind: 'twips', at: 27 },
		17: alpha(10),
		51: word(37),
		52: word(39),
		54: number(42, POINTS, true),
		57: word(69),
	},
	0x95: {
		...lengths(3, 4, PAGE),
		3: number(31, POINTS, true),
		4: number(40, POINTS),
		5: number(49, POINTS),
		6: byte(58),
		7: byte(59),
		8: text(60),
		9: word(64),
		11: number(67, POINTS, true),
		12: number(76, PAGE),
		13: byte(85),
	},
	0x98: lengths(4),
	0x99: { ...lengths(4), 4: byte(36), 5: flag(37), 6: text(38) },
	0x9b: { ...TRANSFORM, 7: flag(63), 8: flag(64), 9: byte(65) },
	0x9c: TRANSFORM,
	0x9d: lengths(4),
	0x9e: { ...lengths(2), ...run(2, 4, (i) => any(18 + i * 9)) },
	0x9f: lengths(6),
	0xa0: bytes(20, 0),
	// Text field: value, format, type and the choices of Visio's dialog.
	0xa1: { 0: any(7), 2: any(17), 3: word(26), 4: byte(28), 5: byte(29), 6: byte(30) },
	0xa3: { 0: text(0), 1: text(4) },
	0xa4: {
		...bits(8, 0),
		...bytes(6, 1, 8),
		14: byte(8),
		15: byte(10),
		16: text(12),
		...bits(3, 16, 17),
		25: byte(17),
		26: word(18),
		27: text(20),
		28: double(24),
	},
	0xa7: { 0: text(0) },
	0xa8: { 0: text(0), 1: text(4), 2: color(8), 10: text(20), ...run(3, 7, (i) => flag(13 + i)) },
	0xa9: {
		0: text(0),
		1: text(4),
		2: text(8),
		4: byte(21),
		5: byte(22),
		...bits(4, 23, 6),
		14: text(24),
		15: text(28),
		16: text(32),
	},
	0xaa: { ...lengths(4), 4: byte(36), 5: byte(37), 6: flag(38), 7: byte(39), 8: text(40) },
	0xb4: { 0: any(0), 1: text(9) },
	0xb6: {
		0: any(0),
		1: text(9),
		2: text(13),
		3: text(17),
		4: text(21),
		5: byte(25),
		...bits(3, 27, 6),
		14: word(28),
		15: byte(30),
	},
	0xa5: { ...lengths(2), 2: double(18), 3: double(26), 4: double(34), 5: word(42) },
	0xa6: { ...lengths(2), 2: double(18) },
	0xb7: {
		0: byte(0),
		1: byte(1),
		...lengths(4, 2, UNIT_DRAWING, 2),
		6: byte(38),
		7: byte(39),
		...lengths(4, 40, UNIT_DRAWING, 8),
	},
	0xbc: { 0: byte(0), ...bits(7, 1, 1), 9: byte(2), 10: byte(3), 19: word(5) },
	0xbd: { 0: double(0), ...run(1, 7, (i) => share(8 + i * 2)), 8: byte(22) },
	0xbe: { 0: byte(0), 1: byte(1), ...bits(4, 2, 2) },
	0xbf: { ...bits(4, 0), ...bytes(15, 1, 8) },
	0xc0: {
		...bits(5, 0),
		...bytes(8, 1, 8),
		...lengths(8, 9, UNIT_DRAWING, 16),
		24: double(81),
		25: double(89),
		...bytes(5, 97, 26),
	},
	0xc1: lengths(2),
	0xc3: { ...lengths(2), ...run(2, 4, (i) => double(18 + i * 8)) },
	0xc8: {
		...lengths(4, 0, PAGE),
		4: double(36),
		5: double(44),
		6: word(52),
		7: word(54),
		...bits(4, 56, 8),
		16: byte(57),
		17: byte(58),
		18: byte(60),
	},
};

/** Cells whose double or byte is shown as a share of one. */
const PERCENT_DOUBLES = new Set(['134.14', '146.37', '164.28', '200.4', '200.5']);
/** Bytes of a text reference: the text stands in the formula, or is inherited. */
export const VSD_TEXT_IN_FORMULA = 0xfffffffd;
export const VSD_TEXT_INHERITED = 0xfffffffe;

/** Where a cell keeps its value; undefined for a record or cell that is not known. */
export function vsdCellForm(type: number, cell: number): VsdCellForm | undefined {
	const forms = FORMS[type];
	return forms && (forms[cell] ?? none);
}

/** Bytes that a value takes at its place. */
export function vsdFormLength(form: VsdCellForm): number {
	switch (form.kind) {
		case 'number':
		case 'any':
			return 9;
		case 'double':
			return 8;
		case 'text':
			return 4;
		case 'color':
			return 5;
		case 'word':
		case 'share':
		case 'twips':
			return 2;
		case 'none':
			return 0;
		default:
			return 1;
	}
}

/** Class ids of values that do not fit in nine bytes, by the number that they start with. */
const EXTENDED = Uint8Array.of(0xd0, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46);
const AREA = 0x83;
const POINT = 0x85;

export interface VsdStoredCell {
	readonly value: VsdFormulaValue;
	/** The text is the one that the cell's formula spells out. */
	readonly literal?: true;
	readonly inheritedText?: true;
}

function extendedValue(data: Uint8Array, block: VsdCellBlock | undefined): VsdFormulaValue {
	if (!block || block.length < 32) return unsupported('unsupported-cell-value');
	const view = dataView(data);
	const start = block.offset + 6;
	const kind = data[start];
	if (kind === AREA) {
		const from = start + 16;
		return vsdNumber(view.getFloat64(from, true), data[from + 8]!, view.getInt8(from + 9));
	}
	if (kind !== POINT || block.length < 40) return unsupported('unsupported-cell-value');
	const place = (offset: number) =>
		vsdNumber(view.getFloat64(offset + 1, true), data[offset]!);
	return { kind: 'point', x: place(start + 16), y: place(start + 25) };
}

/** Value that a cell of a record holds. `texts` are the texts that formulas of the sheet made. */
export function readVsdStoredCell(
	type: number,
	data: Uint8Array,
	cell: number,
	texts: (index: number) => string | undefined,
): VsdStoredCell {
	const form = vsdCellForm(type, cell);
	if (!form) throw new VsdError('unsupported-cell');
	if (data.length < form.at + vsdFormLength(form)) throw new VsdError('cell-bounds');
	const { blocks } = readVsdRecordCells(type, data);
	const error = blocks.find((block) => block.kind === 1 && block.cell === cell);
	if (error && error.length >= 8) {
		return { value: { kind: 'error', code: data[error.offset + 7]! } };
	}
	const view = dataView(data);
	const textAt = (offset: number): VsdStoredCell => {
		const index = view.getUint32(offset, true);
		if (index === VSD_TEXT_IN_FORMULA) return { value: { kind: 'text', value: '' }, literal: true };
		if (index >= 0xfffffffc) return { value: { kind: 'text', value: '' }, inheritedText: true };
		return { value: { kind: 'text', value: texts(index) ?? '' } };
	};
	const plain = (value: number, unit = UNIT_NUMBER): VsdStoredCell => ({
		value: vsdNumber(value, unit),
	});
	switch (form.kind) {
		case 'number':
			return plain(view.getFloat64(form.at + 1, true), data[form.at]!);
		case 'any': {
			const unit = data[form.at]!;
			if (unit === 0x61) return { value: vsdBoolean(data[form.at + 1] !== 0) };
			if (unit === 0xe8) return textAt(form.at + 1);
			if (unit === 0xfb) return { value: colorAt(data, form.at + 1, 0) };
			if (unit === VSD_CURRENCY) {
				const amount = decodeVsdCurrency(data.subarray(form.at, form.at + 9));
				return amount ? { value: { kind: 'currency', ...amount } } : unsupported('unsupported-cell-value');
			}
			if (unit === 0x2a) return plain(view.getInt32(form.at + 1, true), unit);
			if (unit === 0xe9) {
				const block = blocks.find((item) => item.kind === 4 && item.cell === cell);
				return { value: extendedValue(data, block) };
			}
			if (VSD_UNITS.has(unit)) return plain(view.getFloat64(form.at + 1, true), unit);
			return unsupported('unsupported-cell-value');
		}
		case 'double':
			return plain(
				view.getFloat64(form.at, true),
				PERCENT_DOUBLES.has(`${type}.${cell}`) ? UNIT_PERCENT : UNIT_NUMBER,
			);
		case 'share':
			return plain(view.getUint16(form.at, true) / 10_000, UNIT_PERCENT);
		case 'alpha':
			// Visio shows whole percents, which a byte cannot hold exactly.
			return plain(Math.round((data[form.at]! / 255) * 100) / 100, UNIT_PERCENT);
		case 'twips':
			return plain(view.getInt16(form.at, true) / 1440, POINTS);
		case 'word':
			return plain(view.getUint16(form.at, true));
		case 'byte':
			return plain(data[form.at]!);
		case 'flag':
			return { value: vsdBoolean(data[form.at] !== 0) };
		case 'bit':
			return { value: vsdBoolean(!!(data[form.at]! & (1 << form.bit))) };
		case 'color':
			return { value: colorAt(data, form.at, form.shift) };
		case 'text':
			return textAt(form.at);
		case 'none':
			return plain(0);
	}
}

function colorAt(data: Uint8Array, offset: number, shift: number): VsdFormulaValue {
	const index = data[offset]!;
	return {
		kind: 'color',
		red: data[offset + 1]!,
		green: data[offset + 2]!,
		blue: data[offset + 3]!,
		index: index === 0xff ? index : index - shift,
	};
}

/** Tables outside a record that its values refer to. */
export interface VsdValueTables {
	/** Place of a colour in the drawing's table, which gets it when it is new. */
	colorIndex(color: VsdRgb): number;
	color(index: number): VsdRgb | undefined;
	/** Place of a text among those that the sheet's formulas made. */
	textIndex(value: string): number;
	/** What `&` makes of a value. */
	textOf(value: VsdFormulaValue): string;
}

export interface VsdStoredValue {
	readonly data: Uint8Array;
	/** Error that the cell shows; its last value stays. */
	readonly error?: number;
	/** Value that does not fit in the cell. */
	readonly extended?: Uint8Array;
}

const pointLength = (value: Extract<VsdFormulaValue, { kind: 'point' }>): number =>
	Math.sqrt(value.x.value ** 2 + value.y.value ** 2);

/** Store the result of a cell's formula in a copy of its record, converted as the cell needs it.
 * `literal` is set when the formula is one text and nothing else. */
export function storeVsdCellValue(
	type: number,
	source: Uint8Array,
	cell: number,
	value: VsdFormulaValue,
	tables: VsdValueTables,
	literal = false,
): VsdStoredValue {
	const form = vsdCellForm(type, cell);
	if (!form) throw new VsdError('unsupported-cell');
	// Visio shows a text in the formula as it is stored there, with its quotation marks doubled.
	const inFormula = literal && !(value.kind === 'text' && value.value.includes('"'));
	const data = new Uint8Array(source);
	if (data.length < form.at + vsdFormLength(form)) throw new VsdError('cell-bounds');
	if (form.kind === 'none') return { data };
	const put = (bytes: Uint8Array, offset = form.at): VsdStoredValue => {
		data.set(bytes, offset);
		return { data };
	};
	try {
		if (value.kind === 'error') throw new VsdFormulaFailure(value.code);
		if (form.kind === 'any') return storeAny(data, form.at, value, tables, inFormula);
		if (form.kind === 'text') {
			return put(u32(inFormula ? VSD_TEXT_IN_FORMULA : tables.textIndex(tables.textOf(value))));
		}
		if (form.kind === 'color') return storeColor(data, form.at, form.shift, value, tables);
		const amount =
			value.kind === 'point' ? vsdNumber(pointLength(value), UNIT_DRAWING) : numberOf(value);
		const count = amount.value;
		if (!Number.isFinite(count)) throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.number);
		switch (form.kind) {
			case 'number': {
				const kind = VSD_UNITS.get(form.unit)!.kind;
				const own = VSD_UNITS.get(amount.unit)?.kind === kind && amount.unit !== UNIT_DRAWING;
				const keep = own || (form.percent && amount.unit === UNIT_PERCENT);
				const next = form.turn ? fullTurn(count) : count;
				return put(joinBytes([Uint8Array.of(keep ? amount.unit : form.unit), f64(next)]));
			}
			case 'double':
				return put(f64(count));
			case 'share':
			case 'alpha': {
				if (count < 0 || (form.kind === 'alpha' && count > 1) || !shares(amount.unit)) {
					put(form.kind === 'alpha' ? Uint8Array.of(0) : Uint8Array.of(0, 0));
					return { data, error: VSD_FORMULA_ERRORS.value };
				}
				if (form.kind === 'alpha') return put(Uint8Array.of(Math.round(count * 255)));
				return put(short(Math.round(count * 10_000)));
			}
			case 'twips':
				return put(short(Math.round(count * 1440)));
			case 'word':
				return put(short(Math.trunc(count)));
			case 'byte':
				return put(Uint8Array.of(Math.trunc(count) & 0xff));
			case 'flag':
				return put(Uint8Array.of(+(count !== 0)));
			case 'bit': {
				const mask = 1 << form.bit;
				const old = data[form.at]!;
				return put(Uint8Array.of(count ? old | mask : old & ~mask));
			}
		}
	} catch (error) {
		if (!(error instanceof VsdFormulaFailure)) throw error;
		return { data: new Uint8Array(source), error: error.code };
	}
}

const shares = (unit: number): boolean => unit === UNIT_NUMBER || unit === UNIT_PERCENT;
const short = (value: number): Uint8Array => Uint8Array.of(value & 0xff, (value >> 8) & 0xff);

function storeAny(
	data: Uint8Array,
	offset: number,
	value: Exclude<VsdFormulaValue, { kind: 'error' }>,
	tables: VsdValueTables,
	literal: boolean,
): VsdStoredValue {
	const nine = new Uint8Array(9);
	const put = (extended?: Uint8Array): VsdStoredValue => {
		data.set(nine, offset);
		return { data, ...(extended ? { extended } : {}) };
	};
	switch (value.kind) {
		case 'boolean':
			nine.set([0x61, +value.value]);
			return put();
		case 'text':
			nine[0] = 0xe8;
			nine.set(u32(literal ? VSD_TEXT_IN_FORMULA : tables.textIndex(value.value)), 1);
			return put();
		case 'color':
			nine.set([0xfb, tables.colorIndex(value), value.red, value.green, value.blue]);
			return put();
		case 'point': {
			nine.set([0xe9, 0xe1, 1]);
			const place = ({ unit, value: count }: { unit: number; value: number }): Uint8Array[] => [
				Uint8Array.of(unit === UNIT_NUMBER ? UNIT_DRAWING : unit),
				f64(count),
			];
			return put(
				joinBytes([Uint8Array.of(POINT, 1), EXTENDED, ...place(value.x), ...place(value.y)]),
			);
		}
		case 'currency':
			nine.set(encodeVsdCurrency(value.value, value.code) ?? unsupported('unsupported-formula-unit'));
			return put();
		case 'number':
			break;
	}
	if (!Number.isFinite(value.value)) throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.number);
	if (value.power !== 1) {
		nine.set([0xe9, 0x29, 1]);
		return put(
			joinBytes([
				Uint8Array.of(AREA, 1),
				EXTENDED,
				f64(value.value),
				Uint8Array.of(value.unit, value.power & 0xff),
			]),
		);
	}
	nine[0] = value.unit;
	nine.set(f64(value.value), 1);
	return put();
}

function storeColor(
	data: Uint8Array,
	offset: number,
	shift: number,
	value: Exclude<VsdFormulaValue, { kind: 'error' }>,
	tables: VsdValueTables,
): VsdStoredValue {
	let index: number;
	let rgb: VsdRgb | undefined;
	const named = value.kind === 'text' ? /^\s*RGB\((\d+),\s*(\d+),\s*(\d+)\)\s*$/i.exec(value.value) : null;
	if (named) {
		rgb = { red: +named[1]! & 0xff, green: +named[2]! & 0xff, blue: +named[3]! & 0xff };
		index = tables.colorIndex(rgb) + shift;
	} else if (value.kind === 'color') {
		rgb = value;
		index = tables.colorIndex(value) + shift;
	} else {
		// A text that names no colour is black.
		const amount =
			value.kind === 'text' ? (parseVsdNumberText(value.value) ?? vsdNumber(0)) : numberOf(value, true);
		index = Math.trunc(amount.value) & 0xff;
		rgb = index >= shift ? tables.color(index - shift) : undefined;
	}
	data.set([index, rgb?.red ?? 0, rgb?.green ?? 0, rgb?.blue ?? 0], offset);
	return { data };
}

/** Give a cell of a record a formula, or make it a constant, together with its new value. */
export function changeVsdStoredCell(
	type: number,
	cell: number,
	stored: VsdStoredValue,
	formula: Uint8Array | undefined,
	origin: 'local' | 'cached' = 'local',
): Uint8Array {
	const { data } = stored;
	const { layout, blocks } = readVsdRecordCells(type, data);
	const first = layout.flag + 1 + layout.maskBytes;
	const head = new Uint8Array(first);
	head.set(data.subarray(0, first));
	if (origin === 'local') {
		head[layout.flag] = 1;
		const mask = layout.flag + 1 + (cell >>> 3);
		if (cell >>> 3 < layout.maskBytes) {
			const bit = 1 << (cell & 7);
			head[mask] = formula ? head[mask]! & ~bit : head[mask]! | bit;
		} else if (!formula) throw new VsdError('unsupported-cell');
	}
	const replaced = origin === 'local' ? [1, 2, 4] : [1, 4];
	return joinBytes([
		head,
		...blocks
			.filter((block) => block.cell !== cell || !replaced.includes(block.kind))
			.map(({ offset, length }) => data.subarray(offset, offset + length)),
		...(formula && origin === 'local' ? [vsdCellBlock(2, cell, formula)] : []),
		...(stored.error === undefined
			? []
			: [vsdCellBlock(1, cell, Uint8Array.of(0xe0, stored.error))]),
		...(stored.extended ? [vsdCellBlock(4, cell, stored.extended)] : []),
	]);
}

/** Place in a cell that holds the number of a text of its sheet. */
export function visitVsdText(
	type: number,
	cell: number,
	data: Uint8Array,
	visit: (at: number, cell: number) => void,
): void {
	const form = vsdCellForm(type, cell);
	if (form?.kind !== 'text' && form?.kind !== 'any') return;
	if (data.length < form.at + vsdFormLength(form)) return;
	if (form.kind === 'text') visit(form.at, cell);
	// These units stand for texts, whose number follows.
	else if (data[form.at] === 0xe7 || data[form.at] === 0xe8) visit(form.at + 1, cell);
}

/** Places in a record that hold the number of a text. */
export function eachVsdText(type: number, data: Uint8Array, visit: (at: number, cell: number) => void): void {
	vsdCellLayout(type)!.cells.forEach((_, cell) => visitVsdText(type, cell, data, visit));
}
