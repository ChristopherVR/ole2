/** Results of ShapeSheet formulas, and how they turn into numbers and text. */
import { vsdCurrencyText } from './vsd-formula-currency.js';
import { systemDate } from './vsd-formula-date.js';
import { vsdFormulaSettings } from './vsd-formula-settings.js';
import { splitVsdAngle, splitVsdPair, VSD_AREA_UNITS, VSD_PI, VSD_UNIT_PAIRS, VSD_UNITS } from './vsd-formula-names.js';
import { formatVsdNumber } from './vsd-formula-text.js';
import { VsdError } from './vsd-reader.js';

/** Errors as Visio numbers them. */
export const VSD_FORMULA_ERRORS = {
	dimension: 33,
	divideByZero: 39,
	value: 47,
	reference: 55,
	number: 68,
	notAvailable: 74,
} as const;

export interface VsdNumberValue {
	readonly kind: 'number';
	readonly value: number;
	/** Stored unit byte; see `VSD_UNITS`. */
	readonly unit: number;
	/** Power of the unit: 2 for an area. */
	readonly power: number;
}

export type VsdFormulaValue =
	| VsdNumberValue
	| { readonly kind: 'boolean'; readonly value: boolean }
	| { readonly kind: 'text'; readonly value: string }
	| {
			readonly kind: 'color';
			readonly red: number;
			readonly green: number;
			readonly blue: number;
			/** Place in the drawing's colour table, when it is known. */
			readonly index?: number;
	  }
	| { readonly kind: 'point'; readonly x: VsdNumberValue; readonly y: VsdNumberValue }
	| { readonly kind: 'currency'; readonly value: number; readonly code: string }
	| { readonly kind: 'error'; readonly code: number };

export const UNIT_NUMBER = 0x20;
export const UNIT_PERCENT = 0x21;
export const UNIT_DATE = 0x28;
export const UNIT_DAYS = 0x2c;
export const UNIT_DRAWING = 0x40;
export const UNIT_INCHES = 0x41;
export const UNIT_INCH_FRACTION = 0x49;
export const UNIT_FEET = 0x42;
export const UNIT_FEET_INCHES = 0x43;
export const UNIT_ANGLE = 0x50;
export const UNIT_DEGREES = 0x51;
/** Degrees, minutes and seconds. */
export const UNIT_MINUTES = 0x52;
export const UNIT_RADIANS = 0x53;

export const vsdNumber = (value: number, unit = UNIT_NUMBER, power = 1): VsdNumberValue => ({
	kind: 'number',
	value,
	unit: power === 0 ? UNIT_NUMBER : unit,
	power: power === 0 || unit === UNIT_NUMBER || unit === UNIT_PERCENT ? 1 : power,
});
export const vsdText = (value: string): VsdFormulaValue => ({ kind: 'text', value });
export const vsdBoolean = (value: boolean): VsdFormulaValue => ({ kind: 'boolean', value });

/** Leaves a formula with one of the errors that a cell can show. */
export class VsdFormulaFailure extends Error {
	constructor(readonly code: number) {
		super(`formula error ${code}`);
	}
}

export const failValue = (): never => {
	throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.value);
};

/** This library does not know what Visio would show. */
export function unsupported(reason = 'unsupported-formula-function'): never {
	throw new VsdError(reason);
}

const LONG_UNITS: Readonly<Record<string, number>> = {
	in: 0x41,
	inch: 0x41,
	inches: 0x41,
	'"': 0x41,
	ft: 0x42,
	foot: 0x42,
	feet: 0x42,
	"'": 0x42,
	p: 0x33,
	c: 0x36,
	d: 0x35,
	acre: 0x24,
	acres: 0x24,
	ha: 0x25,
	mm: 0x46,
	cm: 0x45,
	m: 0x47,
	km: 0x48,
	mi: 0x44,
	yd: 0x4b,
	pt: 0x32,
	deg: 0x51,
	'°': 0x51,
	rad: 0x53,
	'%': UNIT_PERCENT,
	ed: 0x2c,
	eh: 0x2d,
	em: 0x2e,
	es: 0x2f,
	ew: 0x2b,
};

/** The number that a text shows, with its unit. */
export function parseVsdNumberText(text: string): VsdNumberValue | undefined {
	const clean = text.trim().toLowerCase();
	if (clean === 'true' || clean === 'false') return vsdNumber(clean === 'true' ? 1 : 0);
	if (/^0x[\da-f]{1,8}$/.test(clean)) return vsdNumber(Number(clean));
	// `1/2/2020` is a chain of divisions here.
	if (/^\d+(?:\/\d+){2,}$/.test(clean)) {
		const [first = 0, ...rest] = clean.split('/').map(Number);
		if (rest.every(Boolean)) return vsdNumber(rest.reduce((value, by) => value / by, first));
	}
	const feet = /^([+-]?)(\d+\.?\d*)\s*(?:ft\.?|')\s*(\d+\.?\d*)\s*(?:in\.?|")$/.exec(clean);
	if (feet) {
		const inches = Number(feet[2]) * 12 + Number(feet[3]);
		return vsdNumber(feet[1] === '-' ? -inches : inches, UNIT_FEET_INCHES);
	}
	const pair = /^([+-]?)(\d+\.?\d*)\s*([pc])\s*(-?)(\d+\.?\d*)\s*(pt|d)?$/.exec(clean);
	if (pair) {
		// Visio reads `1p-6` as something else, and a name that does not belong as no number.
		if (pair[4]) return unsupported('unsupported-formula-number');
		if (pair[6] && (pair[6] === 'pt') !== (pair[3] === 'p')) return undefined;
		const unit = pair[3] === 'p' ? 0x31 : 0x34;
		const { whole, part } = VSD_UNIT_PAIRS.get(unit)!;
		const value = Number(pair[2]) * VSD_UNITS.get(whole)!.size + Number(pair[5]) * VSD_UNITS.get(part)!.size;
		return vsdNumber(pair[1] === '-' ? -value : value, unit);
	}
	const match =
		/^([+-]*)(?:(\d+)\s+)?(\d+\.?\d*(?:e[+-]?\d+)?|\.\d+(?:e[+-]?\d+)?)(?:\/(\d+\.?\d*))?\s*([a-z]*\.?|["'%°])$/.exec(
			clean,
		);
	if (!match) return undefined;
	const [, signs = '', whole, amount = '', divisor, name = ''] = match;
	if (whole !== undefined && divisor === undefined) return undefined;
	let unit = name ? LONG_UNITS[name.replace(/\.$/, '')] : UNIT_NUMBER;
	if (unit === 0x24 && name.endsWith('.')) return undefined;
	if (/^[pcd]\.$/.test(name)) return unsupported('unsupported-formula-number');
	if (unit === UNIT_INCHES && whole !== undefined) unit = UNIT_INCH_FRACTION;
	if (unit === undefined || (divisor !== undefined && !Number(divisor))) return undefined;
	let value = Number(amount) / Number(divisor ?? 1) + Number(whole ?? 0);
	if (signs.replaceAll('+', '').length % 2) value = -value;
	const area = VSD_AREA_UNITS.get(unit);
	return area ? vsdNumber(value * area, unit, 2) : vsdNumber(value * VSD_UNITS.get(unit)!.size, unit);
}

/** The number behind a value. `loose` turns text that is no number into 0, as comparisons do. */
export function numberOf(value: VsdFormulaValue, loose = false): VsdNumberValue {
	switch (value.kind) {
		case 'number':
			return value;
		case 'boolean':
			return vsdNumber(+value.value);
		case 'currency':
			return vsdNumber(value.value);
		case 'color':
			// Arithmetic uses the place of a colour in the table.
			return value.index === undefined ? unsupported('unsupported-formula-color') : vsdNumber(value.index);
		case 'text':
			return parseVsdNumberText(value.value) ?? (loose ? vsdNumber(0) : failValue());
		case 'point':
			return loose ? vsdNumber(0) : failValue();
		case 'error':
			throw new VsdFormulaFailure(value.code);
	}
}

const SHORT_SUFFIXES: Readonly<Record<number, string>> = {
	[UNIT_NUMBER]: '',
	[UNIT_PERCENT]: '%',
	0x33: 'P',
	0x35: 'D',
	0x36: 'C',
	0x3f: '"',
	0x40: '"',
	0x41: '"',
	0x42: "'",
	0x49: '"',
	0x50: '°',
	0x51: '°',
};

/** The text that `&` and the text functions make of a value. */
export function textOfValue(value: VsdFormulaValue): string {
	switch (value.kind) {
		case 'text':
			return value.value;
		case 'boolean':
			return value.value ? 'TRUE' : 'FALSE';
		case 'color':
			return `RGB(${value.red}, ${value.green}, ${value.blue})`;
		case 'error':
			throw new VsdFormulaFailure(value.code);
		case 'point':
			return failValue();
		case 'currency':
			return vsdCurrencyText(value.value, value.code, vsdFormulaSettings().locale) ?? unsupported('locale-dependent-formula');
		case 'number':
			break;
	}
	const { value: amount, unit, power } = value;
	const info = VSD_UNITS.get(unit);
	if (!info) return unsupported('unsupported-formula-unit');
	// Dates are written the way the computer is set up to show them.
	if (unit === UNIT_DATE) {
		if (power !== 1) return formatVsdNumber(amount, 'E');
		if (amount < 0) return formatVsdNumber(amount, 'E');
		const { locale } = vsdFormulaSettings();
		return (locale && systemDate(amount, locale)) ?? unsupported('locale-dependent-formula');
	}
	const area = VSD_AREA_UNITS.get(unit);
	if (area) {
		if (power !== 2) return unsupported('unsupported-formula-unit');
		return `${formatVsdNumber(amount / area, 'E')}${unit === 0x24 ? 'ACRES' : 'HA.'}`;
	}
	if (power !== 1) {
		const shown = formatVsdNumber(amount / info.size ** power, 'E');
		// Squares of inches and feet are spelled out, other powers are not.
		const mark = /["']/.test(SHORT_SUFFIXES[unit] ?? '') && power === 2 ? undefined : SHORT_SUFFIXES[unit];
		return `${shown}${mark ?? `${info.name.toUpperCase()}.`}^${power}`;
	}
	if (unit === UNIT_MINUTES) {
		const { sign, degrees, minutes, seconds } = splitVsdAngle(amount);
		const rest = formatVsdNumber(seconds);
		return `${sign}${degrees}°${minutes || rest !== '0' ? `${minutes}'` : ''}${rest === '0' ? '' : `${rest}"`}`;
	}
	if (unit === UNIT_FEET_INCHES) {
		const { sign, whole, part } = splitVsdPair(amount, unit);
		return `${sign}${whole}'${part ? ` ${formatVsdNumber(part, 'E')}"` : ''}`;
	}
	if (VSD_UNIT_PAIRS.has(unit)) {
		const { sign, whole, part } = splitVsdPair(amount, unit);
		return `${sign}${whole}${info.name.toUpperCase()}${formatVsdNumber(part, 'E')}`;
	}
	return `${formatVsdNumber(amount / info.size, 'E')}${SHORT_SUFFIXES[unit] ?? `${info.name.toUpperCase()}.`}`;
}

export function truthOf(value: VsdFormulaValue): boolean {
	return numberOf(value).value !== 0;
}

/** Whole turns taken off an angle. */
export function fullTurn(value: number): number {
	const turns = value / (2 * VSD_PI);
	const rest = (turns - Math.floor(turns)) * 2 * VSD_PI;
	return Math.abs(rest) < 1e-12 || Math.abs(rest - 2 * VSD_PI) < 1e-12 ? 0 : rest;
}
