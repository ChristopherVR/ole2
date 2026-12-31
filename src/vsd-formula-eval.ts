/** Evaluates ShapeSheet formulas the way Visio 16 does.
 *
 * The rules, including the odd ones, were taken from a few thousand formulas that Visio
 * calculated; `test/vsd-formula.test.ts` replays them. Results that depend on fonts or the settings
 * of the system need `vsdFormulaSettings`; those that depend on a theme or on an approximation of
 * Visio's are refused. */
import { hslOf, rgbOf, scaleLightness, shiftHsl, type VsdRgb } from './vsd-formula-color.js';
import {
	datePartsOf,
	dayNumber,
	formatDate,
	fullYear,
	parseDateText,
	type VsdDateParts,
} from './vsd-formula-date.js';
import { formatVsdEscape, formatVsdPicture, vsdFieldPicture } from './vsd-formula-picture.js';
import { VSD_AREA_UNITS, VSD_PI, VSD_UNIT_PAIRS, VSD_UNITS } from './vsd-formula-names.js';
import type { VsdFormulaNode, VsdSheetReference } from './vsd-formula-text.js';
import { isUnknownVsdCurrency, NO_CURRENCY, vsdCurrencyAmount } from './vsd-formula-currency.js';
import { vsdFormulaSettings } from './vsd-formula-settings.js';
import { VSD_OBJECT_SECTION, VSD_TEXT } from './vsd-formula.js';
import type { VsdPath } from './vsd-path.js';
import {
	failValue,
	fullTurn,
	numberOf,
	parseVsdNumberText,
	textOfValue,
	truthOf,
	UNIT_ANGLE,
	UNIT_DATE,
	UNIT_DAYS,
	UNIT_DEGREES,
	UNIT_DRAWING,
	UNIT_FEET_INCHES,
	UNIT_INCH_FRACTION,
	UNIT_MINUTES,
	UNIT_NUMBER,
	UNIT_PERCENT,
	UNIT_RADIANS,
	unsupported,
	VSD_FORMULA_ERRORS,
	vsdBoolean,
	VsdFormulaFailure,
	vsdNumber,
	vsdText,
	type VsdFormulaValue,
	type VsdNumberValue,
} from './vsd-formula-value.js';

type CellNode = Extract<VsdFormulaNode, { kind: 'cell' }>;

/** What a sheet can say about itself in a formula. */
export interface VsdSheetFacts {
	readonly id?: number;
	readonly name?: string;
	/** Object type as Visio numbers it. */
	readonly type?: number;
	readonly typeName?: string;
	readonly text?: string;
	readonly masterName?: string;
	readonly oneDimensional?: boolean;
	readonly pageName?: string;
	readonly pageNumber?: number;
	readonly pageCount?: number;
	readonly data?: readonly [string, string, string];
	readonly document?: Readonly<Record<string, string | number | undefined>>;
}

/** Where an evaluation finds cells and everything else outside the formula. */
export interface VsdFormulaContext {
	read(node: CellNode): VsdFormulaValue;
	/** Whether a cell has a formula or value of its own, or of its master when `local` is false. */
	exists?(node: CellNode, local: boolean): boolean;
	facts?(sheet: VsdSheetReference | undefined): VsdSheetFacts;
	/** Colour at a place in the drawing's table. */
	color?(index: number): VsdRgb | undefined;
	/** Move a point of a sheet to the page, or a point of the page to a sheet. */
	toPage?(sheet: VsdSheetReference | undefined, x: number, y: number): readonly [number, number, number];
	fromPage?(sheet: VsdSheetReference | undefined, x: number, y: number): readonly [number, number, number];
	/** Move a point of the formula's own sheet to its parent. */
	toParent?(x: number, y: number): readonly [number, number];
	/** Days since 30 December 1899, for `NOW`. */
	now?(): number;
	/** The path that a `Path` cell stands for: null for a cell that is none, undefined for a path that
	 * cannot be followed. */
	path?(node: CellNode): VsdPath | null | undefined;
	/** Size in inches of a sheet's text with its margins; undefined when nobody can measure it. */
	measure?(sheet: VsdSheetReference | undefined, width: number | undefined): { width: number; height: number } | undefined;
	/** Result of a sheet's text as a formula; undefined when it is none. */
	evaluateText?(sheet: VsdSheetReference | undefined): VsdFormulaValue | undefined;
	/** Upright box around the formula's own shape and its pin, in coordinates of the parent. */
	bounds?(): VsdBounds | undefined;
}

export interface VsdBounds {
	readonly left: number;
	readonly right: number;
	readonly bottom: number;
	readonly top: number;
	readonly pinX: number;
	readonly pinY: number;
}

const TOLERANCE = 1e-9;
/** The unit of the drawing gives way to any other. */
const isWeak = ({ unit }: VsdNumberValue): boolean => unit === UNIT_NUMBER || unit === UNIT_DRAWING;
const isPlain = ({ unit }: VsdNumberValue): boolean => unit === UNIT_NUMBER || unit === UNIT_PERCENT;

function mainUnit(a: VsdNumberValue, b: VsdNumberValue): number {
	if (a.unit === UNIT_NUMBER) return b.unit;
	if (isWeak(a) && !isWeak(b)) return b.unit;
	return a.unit;
}
const powerOf = (value: VsdNumberValue): number => (isPlain(value) ? 0 : value.power);
/** A number with its unit, as it stands in the formula. */
const isWritten = (node: VsdFormulaNode): boolean =>
	node.kind === 'group' ? isWritten(node.operand) : node.kind === 'number' && node.value >= 0;
const kindOf = (value: VsdNumberValue): string => VSD_UNITS.get(value.unit)?.kind ?? 'number';
/** The number that is shown, without its unit. A pair of units counts in its smaller one here. */
const shownSize = ({ unit, power }: VsdNumberValue): number =>
	(VSD_UNITS.get(VSD_UNIT_PAIRS.get(unit)?.part ?? unit)?.size ?? 1) ** power;

/** A product, quotient or root. A length or a volume made of acres is in the drawing's unit. */
const raised = (value: number, unit: number, power: number): VsdNumberValue => {
	if (power === 1 || power === 0) return vsdNumber(value, VSD_AREA_UNITS.has(unit) && power ? UNIT_DRAWING : unit, power);
	const pair = VSD_UNIT_PAIRS.get(unit);
	if (pair) return vsdNumber(value, pair.whole, power);
	if (unit === UNIT_MINUTES) return vsdNumber(value, UNIT_DEGREES, power);
	return vsdNumber(value, VSD_AREA_UNITS.has(unit) && power !== 2 ? UNIT_DRAWING : unit, power);
};

/** `written` is set for a number over one with a unit that both stand in the formula, as in `5/8 in`. */
function arithmetic(operator: string, a: VsdNumberValue, b: VsdNumberValue, written = false): VsdNumberValue {
	const unit = mainUnit(a, b);
	if (operator === '+' || operator === '-') {
		const value = operator === '+' ? a.value + b.value : a.value - b.value;
		if (a.unit === UNIT_DATE && b.unit === UNIT_DATE && operator === '-') return vsdNumber(value, UNIT_DAYS);
		if (b.unit === UNIT_DATE && b.power === 1 && operator === '+') return vsdNumber(value, UNIT_DATE);
		const other = a.unit === unit ? b : a;
		const main = a.unit === unit ? a : b;
		// Two different powers, such as a length and an area, add up to a length.
		const same = other.unit === UNIT_NUMBER || (!isPlain(other) && other.power === main.power);
		if (same) return vsdNumber(value, unit, main.power);
		return vsdNumber(value, VSD_AREA_UNITS.has(unit) ? UNIT_DRAWING : unit);
	}
	if (operator === '*') return raised(a.value * b.value, unit, isPlain(a) && isPlain(b) ? 1 : powerOf(a) + powerOf(b));
	if (operator === '/') {
		if (b.value === 0) throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.divideByZero);
		const value = a.value / b.value;
		if (isPlain(b)) {
			if (a.unit !== UNIT_NUMBER || b.unit === UNIT_NUMBER) return vsdNumber(value, a.unit, a.power);
			if (!written) return vsdNumber(value, UNIT_PERCENT);
		} else if (!isPlain(a)) {
			return raised(value, a.unit === UNIT_DRAWING ? UNIT_DRAWING : unit, a.power - b.power);
		} else if (a.unit === UNIT_PERCENT) return vsdNumber(value, UNIT_PERCENT);
		else if (!written) return raised(value, unit, -b.power);
		// `5/8 in` is a number of inches: divided as shown, it keeps the unit.
		const size = VSD_AREA_UNITS.get(b.unit) ?? VSD_UNITS.get(b.unit)!.size ** b.power;
		return vsdNumber((a.value / (b.value / size)) * size, b.unit, b.power);
	}
	return power(a, b);
}

function power(a: VsdNumberValue, b: VsdNumberValue): VsdNumberValue {
	const exponent = b.value;
	if ((a.value === 0 && exponent <= 0) || (a.value < 0 && !Number.isInteger(exponent))) {
		throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.number);
	}
	const next = powerOf(a) * exponent;
	if (Math.abs(next - Math.round(next)) > TOLERANCE) {
		throw new VsdFormulaFailure(VSD_FORMULA_ERRORS.dimension);
	}
	const value = a.value ** exponent;
	if (isPlain(a)) return vsdNumber(value, a.unit);
	return raised(value, a.unit, Math.round(next));
}

function compare(operator: string, left: VsdFormulaValue, right: VsdFormulaValue): boolean {
	const color = (value: VsdFormulaValue): VsdFormulaValue => value;
	const difference = numberOf(color(left), true).value - numberOf(color(right), true).value;
	const same = Math.abs(difference) < TOLERANCE;
	switch (operator) {
		case '=':
			return same;
		case '<>':
			return !same;
		case '<':
			return !same && difference < 0;
		case '<=':
			return same || difference < 0;
		case '>':
			return !same && difference > 0;
		default:
			return same || difference > 0;
	}
}

/** Low 16 bits of a number, which is what the bit functions work on. */
function word(value: number): number {
	const whole = Math.trunc(value);
	return Math.abs(whole) > 0x7fffffff ? 0 : whole & 0xffff;
}

const money = (value: number, code: string): VsdFormulaValue => ({
	kind: 'currency',
	value: vsdCurrencyAmount(value) ?? unsupported('unsupported-formula-number'),
	code,
});
const angle = (value: number): VsdNumberValue => vsdNumber(value, UNIT_ANGLE);
const plain = (value: number): VsdNumberValue => vsdNumber(value);
const fail = (code: number): never => {
	throw new VsdFormulaFailure(code);
};
/** Round a number as it is shown, the way Visio does. It rounds acres and hectares right, and then
 * multiplies by the side of a square of that size, which gives a value thousands of times too small.
 * Of a pair of units it rounds only the smaller one, and adds that to the larger one even below zero:
 * for `-(1 p 6.5)` `INT` gives `-0 p 6`. */
function roundShown(value: VsdNumberValue, round: (shown: number) => number): VsdNumberValue {
	const pair = VSD_UNIT_PAIRS.get(value.unit);
	const amount = value.value;
	if (pair) {
		const [whole, part] = [VSD_UNITS.get(pair.whole)!.size, VSD_UNITS.get(pair.part)!.size];
		const ratio = Math.abs(amount) / whole;
		const count = Math.trunc(ratio);
		// Every pair has twelve of the smaller unit.
		return kept(value, Math.sign(amount) * count * whole + round((ratio - count) * 12) * part);
	}
	if (value.unit === UNIT_MINUTES && value.power === 1) return roundMinutes(amount, round);
	// Visio takes the rounded areas and volumes for lengths.
	const area = VSD_AREA_UNITS.get(value.unit);
	return kept(value, round(amount / (area ?? shownSize(value))) * VSD_UNITS.get(value.unit)!.size);
}

/** An angle in degrees, minutes and seconds is rounded in its seconds. */
function roundMinutes(value: number, round: (shown: number) => number): VsdNumberValue {
	const { size } = VSD_UNITS.get(UNIT_MINUTES)!;
	// Visio adds the minutes to the degrees even below zero.
	const degrees = Math.trunc(value / size);
	const rest = Math.abs(value / size - degrees) * 60;
	const minutes = Math.trunc(rest);
	return vsdNumber((degrees + (minutes * 60 + round((rest - minutes) * 60)) / 3600) * size, UNIT_MINUTES);
}
/** Numbers without a unit keep none; true, false, colours and money become numbers. */
const kept = (from: VsdNumberValue, value: number): VsdNumberValue => vsdNumber(value, from.unit, from.power);

function rounded(value: VsdNumberValue, digits: VsdNumberValue, round: (value: number) => number): VsdNumberValue {
	const scale = 10 ** Math.trunc(digits.value);
	return roundShown(value, (shown) => (Math.sign(shown) * round(Math.abs(shown) * scale)) / scale);
}

function multiple(value: VsdNumberValue, step: VsdNumberValue | undefined, up: boolean): VsdNumberValue {
	const area = VSD_AREA_UNITS.get(value.unit);
	const size = area ?? (VSD_UNIT_PAIRS.has(value.unit) ? VSD_UNITS.get(value.unit)!.size : shownSize(value));
	const shown = value.value / size;
	const by = step?.value ?? (Math.sign(shown) || 1);
	if (by === 0 || shown === 0) return kept(value, 0);
	if (shown * by < 0) fail(VSD_FORMULA_ERRORS.number);
	const ratio = shown / by;
	return kept(value, (up ? Math.ceil(ratio) : Math.trunc(ratio)) * by * size);
}

function rgb(red: number, green: number, blue: number): VsdFormulaValue {
	const channel = (value: number): number => Math.trunc(value) & 0xff;
	return { kind: 'color', red: channel(red), green: channel(green), blue: channel(blue) };
}
const colorValue = ({ red, green, blue }: VsdRgb): VsdFormulaValue => ({ kind: 'color', red, green, blue });

/** A date of the kind that cells hold; text is read as US English. */
function dateOf(value: VsdFormulaValue): number {
	if (value.kind === 'text') {
		const parsed = parseDateText(value.value);
		if (parsed === 'unsupported') return unsupported('locale-dependent-formula');
		return parsed ?? failValue();
	}
	return numberOf(value).value;
}

/** Functions whose results Visio counts with, and those that calculate. Others were not measured. */
const COUNTING = new Set(
	'BITAND BITNOT BITOR BITXOR BLUE DAY DAYOFYEAR GREEN HOUR HUE LUM MINUTE MONTH RED SAT SECOND WEEKDAY YEAR'.split(' '),
);
const CALCULATING = new Set(
	('ABS CEILING COS FIND FLOOR ID INT INTUP LEN LN LOG10 MAX MIN MODULUS PAGECOUNT PAGENUMBER POW ROUND SEGMENTCOUNT ' +
		'SIGN SIN SQRT SUM TRUNC TYPE').split(' '),
);
const USER_SECTION = 0xf2;

/** Whether a whole number is one that Visio counts with, which it shows without decimals, or the result of
 * a calculation. Undefined where that is not known. */
function isCount(evaluator: Evaluator, node: VsdFormulaNode, value: number): boolean | undefined {
	switch (node.kind) {
		case 'group':
			return isCount(evaluator, node.operand, value);
		case 'number':
			return node.value >= 0 && node.value <= 0xffff;
		case 'negate':
		case 'binary':
			return false;
		case 'cell':
			// Cells of the user hold calculated numbers, whatever their formula is.
			return node.address.section === USER_SECTION ? false : undefined;
		case 'call': {
			const { name, arguments: items } = node;
			if (name === 'IF') return isCount(evaluator, items[truthOf(evaluator.run(items[0]!)) ? 1 : 2]!, value);
			if (name === 'GUARD') return isCount(evaluator, items[0]!, value);
			// The place in a list is a count, but not that there is none.
			if (name === 'LOOKUP') return value >= 0;
			return COUNTING.has(name) || (CALCULATING.has(name) ? false : undefined);
		}
		default:
			return undefined;
	}
}

type Call = (evaluator: Evaluator, items: readonly VsdFormulaNode[]) => VsdFormulaValue;

/** Functions of numbers only: arguments are checked from the last to the first, as Visio does. */
const numeric =
	(run: (...values: VsdNumberValue[]) => VsdFormulaValue): Call =>
	(evaluator, items) =>
		run(...evaluator.numbers(items));
const unary = (run: (value: number) => number, unit = UNIT_NUMBER): Call =>
	numeric((value) => vsdNumber(run(value!.value), unit));
const textual =
	(run: (values: readonly string[]) => VsdFormulaValue): Call =>
	(evaluator, items) =>
		run(evaluator.values(items).map(textOfValue));
const datePart = (part: keyof VsdDateParts): Call => (evaluator, items) => {
	const [value] = evaluator.values(items);
	const date = dateOf(value!);
	if (date < 0) return failValue();
	return plain(datePartsOf(date)[part]);
};
const fact =
	(read: (facts: VsdSheetFacts) => string | number | boolean | undefined): Call =>
	(evaluator, items) => {
		const [, ...rest] = items;
		const node = items[0];
		if (rest.length || (node && node.kind !== 'cell')) return unsupported();
		const facts = evaluator.context.facts?.(node?.kind === 'cell' ? node.sheet : undefined);
		const value = facts && read(facts);
		if (value === undefined) return unsupported();
		if (typeof value === 'boolean') return vsdBoolean(value);
		return typeof value === 'string' ? vsdText(value) : plain(value);
	};
const property = (name: string): Call => (evaluator) => {
	const value = evaluator.context.facts?.(undefined).document?.[name];
	if (value === undefined) return unsupported();
	return typeof value === 'number' ? vsdNumber(value, UNIT_DATE) : vsdText(value);
};
const errorCheck = (test: (code: number) => boolean): Call => (evaluator, items) => {
	try {
		evaluator.run(items[0]!);
		return vsdBoolean(false);
	} catch (error) {
		if (error instanceof VsdFormulaFailure) return vsdBoolean(test(error.code));
		throw error;
	}
};
/** Things that Visio does when a cell is triggered. They have no result worth keeping. */
const action: Call = () => plain(0);
const quiet: Call = () => vsdBoolean(false);

function lists(values: readonly VsdFormulaValue[]): { items: string[]; separator: string } {
	const separator = (values[2] ? textOfValue(values[2]) : '') || ';';
	return { items: textOfValue(values[1]!).split(separator), separator };
}

/** `lookup` ignores case and the spaces around an entry. */
function choose(evaluator: Evaluator, items: readonly VsdFormulaNode[], most: boolean): VsdFormulaValue {
	let best: VsdNumberValue | undefined;
	for (const value of evaluator.values(items)) {
		let next: VsdNumberValue;
		if (value.kind === 'text') {
			const parsed = parseVsdNumberText(value.value);
			if (!parsed) continue;
			next = parsed;
		} else if (value.kind === 'point') next = lengthOf(value);
		else next = numberOf(value);
		if (!best || (most ? next.value > best.value : next.value < best.value)) best = next;
	}
	return best ?? plain(0);
}

const lengthOf = ({ x, y }: Extract<VsdFormulaValue, { kind: 'point' }>): VsdNumberValue =>
	vsdNumber(Math.sqrt(x.value ** 2 + y.value ** 2), UNIT_DRAWING);
/** The length of a point, or the number of anything else. */
const sizeOf = (value: VsdFormulaValue): VsdNumberValue =>
	value.kind === 'point' ? lengthOf(value) : numberOf(value);
const whole = (value: VsdNumberValue, round: (value: number) => number): VsdNumberValue =>
	roundShown(value, (shown) => {
		const near = Math.round(shown);
		return Math.abs(shown - near) < TOLERANCE ? near : round(shown);
	});

function find(text: string, inside: string, from: number, ignoreCase: boolean): number {
	return ignoreCase
		? inside.toLowerCase().indexOf(text.toLowerCase(), from)
		: inside.indexOf(text, from);
}

function substitute(values: readonly VsdFormulaValue[]): VsdFormulaValue {
	const [text, old, next] = values.slice(0, 3).map(textOfValue) as [string, string, string];
	const only = values[3] && Math.trunc(numberOf(values[3]).value);
	const ignoreCase = !!values[4] && truthOf(values[4]);
	if (only !== undefined && only < 1) return failValue();
	if (!old) return vsdText(text);
	let output = '';
	let at = 0;
	for (let count = 1; ; count++) {
		const found = find(old, text, at, ignoreCase);
		if (found < 0) return vsdText(output + text.slice(at));
		output += text.slice(at, found) + (only === undefined || only === count ? next : old);
		at = found + old.length;
	}
}

/** Where two lines meet, each given as a point and an angle. */
function crossing(lines: readonly VsdNumberValue[]): { readonly x: number; readonly y: number } {
	const [x1, y1, angle1, x2, y2, angle2] = lines.map((item) => item.value) as [
		number, number, number, number, number, number,
	];
	const [cos1, sin1, cos2, sin2] = [Math.cos(angle1), Math.sin(angle1), Math.cos(angle2), Math.sin(angle2)];
	const turn = cos1 * sin2 - sin1 * cos2;
	if (Math.abs(turn) < TOLERANCE) return unsupported();
	const along = ((x2 - x1) * sin2 - (y2 - y1) * cos2) / turn;
	return { x: x1 + along * cos1, y: y1 + along * sin1 };
}

const isText = ({ address }: CellNode): boolean =>
	address.section === VSD_OBJECT_SECTION && address.row === VSD_TEXT.row && address.cell === VSD_TEXT.cell;

/** A function of a path and numbers, of which the one at `segment` names a part of the path. */
const onPath =
	(run: (path: VsdPath, values: readonly (number | undefined)[]) => VsdFormulaValue, segment?: number, counts = false): Call =>
	(evaluator, [node, ...rest]) => {
		const { context } = evaluator;
		if (!context.path) return unsupported();
		const values = evaluator.numbers(rest).map(({ value }) => value);
		const path = node?.kind === 'cell' ? context.path(node) : null;
		if (path === null) return fail(VSD_FORMULA_ERRORS.reference);
		if (!path) return unsupported();
		if (segment !== undefined) {
			const number = Math.trunc(values[segment] ?? 0);
			if (number && path.segmentLength(number) === undefined) return fail(VSD_FORMULA_ERRORS.reference);
			values[segment] = number;
		}
		if (path.endless && !counts) return fail(VSD_FORMULA_ERRORS.notAvailable);
		return run(path, values);
	};

/** A side of the box around the shape, or a distance in it; other numbers give 0. */
const onBounds =
	(run: (bounds: VsdBounds) => readonly number[]): Call =>
	(evaluator, items) => {
		const which = Math.trunc(numberOf(evaluator.values(items)[0]!).value);
		return plain(run(evaluator.context.bounds?.() ?? unsupported())[which] ?? 0);
	};

const FUNCTIONS: Readonly<Record<string, Call>> = {
	ABS: numeric((a) => kept(a!, Math.abs(a!.value))),
	ACOS: unary((a) => (Math.abs(a) > 1 ? fail(VSD_FORMULA_ERRORS.number) : Math.acos(a)), UNIT_ANGLE),
	ANG360: numeric((a) => vsdNumber(fullTurn(a!.value), kindOf(a!) === 'angle' ? a!.unit : UNIT_ANGLE)),
	ANGLEALONGPATH: onPath((path, [travel, segment]) => angle(path.angle(travel ?? 0, segment) ?? unsupported('unsupported-formula-path')), 1),
	ANGLETOLOC: (evaluator, items) => evaluator.moveAngle(items, true),
	ANGLETOPAR: (evaluator, items) => evaluator.moveAngle(items, false),
	ARG: (evaluator, items) => (items[1] ? evaluator.run(items[1]) : plain(0)),
	ASIN: unary((a) => (Math.abs(a) > 1 ? fail(VSD_FORMULA_ERRORS.number) : Math.asin(a)), UNIT_ANGLE),
	ATAN: unary(Math.atan, UNIT_ANGLE),
	ATAN2: numeric((y, x) => angle(Math.atan2(y!.value, x!.value))),
	BITAND: numeric((a, b) => plain(word(a!.value) & word(b!.value))),
	BITNOT: numeric((a) => plain(~word(a!.value) & 0xffff)),
	BITOR: numeric((a, b) => plain(word(a!.value) | word(b!.value))),
	BITXOR: numeric((a, b) => plain(word(a!.value) ^ word(b!.value))),
	BLEND: (evaluator, items) => {
		const share = numberOf(evaluator.run(items[2]!)).value;
		const [a, b] = [evaluator.color(items[0]!), evaluator.color(items[1]!)];
		if (share < 0 || share > 1) return failValue();
		const mix = (from: number, to: number): number => from + (to - from) * share;
		return rgb(mix(a.red, b.red), mix(a.green, b.green), mix(a.blue, b.blue));
	},
	BLUE: (evaluator, items) => plain(evaluator.color(items[0]!).blue),
	BOUND: (evaluator, items) => {
		const [value, mode, ...ranges] = evaluator.numbers(items) as [VsdNumberValue, VsdNumberValue, ...VsdNumberValue[]];
		if (ranges.length % 3) return failValue();
		const rule = Math.trunc(mode.value);
		if (rule === 2) return value;
		let best: number | undefined;
		for (let i = 0; i < ranges.length; i += 3) {
			if (ranges[i]!.value) continue;
			const [low, high] = [ranges[i + 1]!.value, ranges[i + 2]!.value];
			const inside = value.value >= low && value.value <= high;
			if (rule === 1 && !inside) return unsupported();
			const next = Math.max(low, Math.min(high, value.value));
			if (best === undefined || Math.abs(next - value.value) < Math.abs(best - value.value)) best = next;
		}
		return kept(value, best ?? value.value);
	},
	BOUNDINGBOXDIST: onBounds(({ left, right, bottom, top, pinX, pinY }) => [
		right - left,
		top - bottom,
		pinX - left,
		right - pinX,
		top - pinY,
		pinY - bottom,
		pinX - (left + right) / 2,
		pinY - (bottom + top) / 2,
	]),
	BOUNDINGBOXRECT: onBounds(({ left, right, bottom, top }) => [left, right, top, bottom]),
	CEILING: (evaluator, items) => evaluator.step(items, true),
	CHAR: numeric((a) => {
		const code = Math.trunc(a!.value);
		if (code < 1 || code > 255) return failValue();
		return vsdText(new TextDecoder('windows-1252').decode(Uint8Array.of(code)));
	}),
	CATEGORY: property('category'),
	COMPANY: property('company'),
	COS: unary(Math.cos),
	COSH: unary(Math.cosh),
	CREATOR: property('author'),
	CY: (evaluator, items) => {
		const [amount, named] = evaluator.values(items);
		// Without a code the currency is that of the computer.
		const own = vsdFormulaSettings().locale?.currency?.code;
		const code = named ? textOfValue(named).toUpperCase() : (own ?? unsupported('locale-dependent-formula'));
		// The currency of whatever system shows the drawing.
		if (code === 'SYS') return unsupported('locale-dependent-formula');
		if (isUnknownVsdCurrency(code)) return failValue();
		return money(numberOf(amount!).value, code);
	},
	DATE: numeric((y, m, d) => {
		const year = fullYear(Math.trunc(y!.value));
		if (year < 1601) return fail(VSD_FORMULA_ERRORS.number);
		return vsdNumber(dayNumber(year, Math.trunc(m!.value), Math.trunc(d!.value)), UNIT_DATE);
	}),
	DATETIME: (evaluator, items) => vsdNumber(dateOf(evaluator.values(items)[0]!), UNIT_DATE),
	DATEVALUE: (evaluator, items) => vsdNumber(Math.floor(dateOf(evaluator.values(items)[0]!)), UNIT_DATE),
	DAY: datePart('day'),
	DAYOFYEAR: datePart('dayOfYear'),
	DECIMALSEP: () => vsdText('.'),
	DEFAULTEVENT: action,
	DEG: numeric((a) => vsdNumber(a!.value, UNIT_DEGREES)),
	DEPENDSON: () => vsdBoolean(false),
	DESCRIPTION: property('comments'),
	DOCCREATION: property('created'),
	DOCLASTSAVE: property('modified'),
	EVALCELL: (evaluator, items) => {
		const [node] = items;
		return node?.kind === 'cell' ? evaluator.run(node) : failValue();
	},
	FIND: (evaluator, items) => {
		const values = evaluator.values(items);
		const [text, inside] = values.slice(0, 2).map(textOfValue) as [string, string];
		const start = values[2] ? Math.trunc(numberOf(values[2]).value) : 1;
		if (start < 1 || start > Math.max(1, inside.length)) return failValue();
		const at = find(text, inside, start - 1, !!values[3] && truthOf(values[3]));
		return at < 0 ? failValue() : plain(at + 1);
	},
	FIELDPICTURE: (evaluator, items) => {
		const number = Math.trunc(numberOf(evaluator.values(items)[0]!).value);
		return vsdText(vsdFieldPicture(number) ?? unsupported('unsupported-formula-picture'));
	},
	FLOOR: (evaluator, items) => evaluator.step(items, false),
	FORMAT: (evaluator, items) => {
		const [value, picture] = evaluator.values(items);
		const shape = textOfValue(picture!);
		if (value!.kind === 'number' && value.unit === UNIT_NUMBER && /^@[+-]?$/.test(shape) && Number.isInteger(value.value)) {
			const whole = isCount(evaluator, items[0]!, value.value);
			if (whole === undefined) return unsupported('unsupported-formula-picture');
			if (whole) return vsdText(`${value.value}`);
		}
		// An entry of a list that has a unit is not taken as it is written.
		if (value!.kind === 'text' && shape.includes('@') && items[0]!.kind === 'call' && items[0]!.name === 'INDEX') {
			const unit = parseVsdNumberText(value!.value)?.unit ?? UNIT_NUMBER;
			if (unit !== UNIT_NUMBER) return unsupported('unsupported-formula-picture');
		}
		return vsdText(formatVsdValue(value!, shape));
	},
	FORMATEX: (evaluator, items) => {
		const values = items.map((item) => (item.kind === 'missing' ? vsdText('') : evaluator.run(item)));
		const [value, picture] = values;
		const input = values[2] && parseVsdNumberText(`1 ${textOfValue(values[2])}`);
		const output = values[3] && parseVsdNumberText(`1 ${textOfValue(values[3])}`);
		let amount = numberOf(value!);
		if (input && amount.unit === UNIT_NUMBER) amount = vsdNumber(amount.value * input.value, input.unit);
		if (output && output.unit !== UNIT_NUMBER) amount = vsdNumber(amount.value, output.unit);
		return vsdText(formatVsdValue(amount, textOfValue(picture!)));
	},
	FORMULAEXISTS: (evaluator, items) => evaluator.exists(items, false),
	GRAVITY: numeric((a, low, high) => {
		const value = fullTurn(a!.value);
		const limits = [low?.value ?? VSD_PI / 2, high?.value ?? VSD_PI * 1.5].sort((x, y) => x - y);
		return vsdNumber(
			value > limits[0]! && value <= limits[1]! ? VSD_PI : 0,
			kindOf(a!) === 'angle' ? a!.unit : UNIT_ANGLE,
		);
	}),
	GREEN: (evaluator, items) => plain(evaluator.color(items[0]!).green),
	GUARD: (evaluator, items) => evaluator.run(items[0]!),
	HOUR: datePart('hour'),
	HSL: numeric((h, s, l) => {
		const part = (value: VsdNumberValue | undefined): number =>
			Math.min(240, Math.trunc(value!.value) & 0xff);
		return colorValue(rgbOf([part(h), part(s), part(l)]));
	}),
	HUE: (evaluator, items) => plain(hslOf(evaluator.color(items[0]!))[0]),
	HUEDIFF: (evaluator, items) => evaluator.colorDifference(items, 0),
	HYPERLINKBASE: property('hyperlinkBase'),
	ID: fact(({ id }) => id),
	INDEX: (evaluator, items) => {
		const values = evaluator.values(items);
		const { items: entries } = lists(values);
		const at = Math.trunc(numberOf(values[0]!).value);
		return entries[at] === undefined ? (values[3] ?? vsdText('')) : vsdText(entries[at]);
	},
	INT: (evaluator, items) => evaluator.whole(items, Math.floor),
	INTERSECTX: numeric((...lines) => kept(lines[0]!, crossing(lines).x)),
	INTERSECTY: numeric((...lines) => kept(lines[1]!, crossing(lines).y)),
	INTUP: (evaluator, items) => evaluator.whole(items, Math.ceil),
	IS1D: fact(({ oneDimensional }) => oneDimensional),
	ISERR: errorCheck((code) => code !== VSD_FORMULA_ERRORS.notAvailable),
	ISERRNA: errorCheck((code) => code === VSD_FORMULA_ERRORS.notAvailable),
	ISERROR: errorCheck(() => true),
	ISERRVALUE: errorCheck((code) => code === VSD_FORMULA_ERRORS.value),
	KEYWORDS: property('keywords'),
	LEFT: (evaluator, items) => {
		const values = evaluator.values(items);
		const count = values[1] ? Math.trunc(numberOf(values[1]).value) : 1;
		const text = textOfValue(values[0]!);
		return vsdText(count < 0 ? text : text.slice(0, count));
	},
	LEN: textual(([text]) => plain(Math.min(text!.length, [...text!].length === text!.length ? text!.length : unsupported()))),
	LISTSEP: () => vsdText(','),
	LN: numeric((a) => (a!.value > 0 ? kept(a!, Math.log(a!.value)) : fail(VSD_FORMULA_ERRORS.number))),
	LOC: (evaluator, items) => {
		const value = evaluator.run(items[0]!);
		return value.kind === 'point' ? value : failValue();
	},
	LOCALFORMULAEXISTS: (evaluator, items) => evaluator.exists(items, true),
	LOCTOLOC: (evaluator, items) => evaluator.movePoint(items),
	LOG10: numeric((a) => (a!.value > 0 ? kept(a!, Math.log10(a!.value)) : fail(VSD_FORMULA_ERRORS.number))),
	LOOKUP: (evaluator, items) => {
		const values = evaluator.values(items);
		const wanted = textOfValue(values[0]!).trim().toLowerCase();
		if (!textOfValue(values[1]!)) return plain(wanted ? -1 : 0);
		return plain(lists(values).items.findIndex((item) => item.trim().toLowerCase() === wanted));
	},
	LOWER: textual(([text]) => vsdText(text!.toLowerCase())),
	LUM: (evaluator, items) => plain(hslOf(evaluator.color(items[0]!))[2]),
	LUMDIFF: (evaluator, items) => evaluator.colorDifference(items, 2),
	MAGNITUDE: numeric((a, x, b, y) => {
		const unit = x!.unit === UNIT_NUMBER ? y!.unit : x!.unit;
		return vsdNumber(Math.sqrt((a!.value * x!.value) ** 2 + (b!.value * y!.value) ** 2), unit);
	}),
	MANAGER: property('manager'),
	MAX: (evaluator, items) => choose(evaluator, items, true),
	MID: (evaluator, items) => {
		const [text, from, count] = evaluator.values(items);
		const start = Math.trunc(numberOf(from!).value);
		const length = Math.trunc(numberOf(count!).value);
		if (start < 1) return failValue();
		const rest = textOfValue(text!).slice(start - 1);
		return vsdText(length < 0 ? rest : rest.slice(0, length));
	},
	MIN: (evaluator, items) => choose(evaluator, items, false),
	MINUTE: datePart('minute'),
	MODULUS: (evaluator, items) => {
		const by = numberOf(evaluator.run(items[1]!));
		if (!by.value) return fail(VSD_FORMULA_ERRORS.divideByZero);
		const value = numberOf(evaluator.run(items[0]!));
		return kept(value, value.value - by.value * Math.floor(value.value / by.value));
	},
	MONTH: datePart('month'),
	MSOSHADE: (evaluator, items) => evaluator.lightness(items, false),
	MSOTINT: (evaluator, items) => evaluator.lightness(items, true),
	NA: () => fail(VSD_FORMULA_ERRORS.notAvailable),
	NAME: fact(({ name }) => name),
	NEARESTPOINTONPATH: onPath((path, [x = 0, y = 0]) =>
		plain((path.nearest({ x, y }) ?? (path.nearest({ x, y }) === null ? fail(VSD_FORMULA_ERRORS.notAvailable) : unsupported('unsupported-formula-path'))))),
	NOT: (evaluator, items) => vsdBoolean(!truthOf(evaluator.run(items[0]!))),
	NOW: (evaluator) => vsdNumber(evaluator.context.now?.() ?? unsupported(), UNIT_DATE),
	PAGECOUNT: fact(({ pageCount }) => pageCount),
	PAGENAME: fact(({ pageName }) => pageName),
	PAGENUMBER: fact(({ pageNumber }) => pageNumber),
	PAR: (evaluator, items) => {
		const value = evaluator.run(items[0]!);
		if (value.kind !== 'point') return failValue();
		const { toParent } = evaluator.context;
		if (!toParent) return unsupported();
		const [x, y] = toParent(value.x.value, value.y.value);
		return { kind: 'point', x: vsdNumber(x, value.x.unit), y: vsdNumber(y, value.y.unit) };
	},
	PATHLENGTH: onPath((path, [segment]) => plain(segment ? path.segmentLength(segment)! : path.length), 0),
	PATHSEGMENT: onPath((path, [travel]) => plain(path.segmentAt(travel ?? 0))),
	PI: () => plain(VSD_PI),
	PNT: numeric((x, y) => ({ kind: 'point', x: x!, y: y! })),
	PNTX: (evaluator, items) => evaluator.coordinate(items[0]!, 'x'),
	PNTY: (evaluator, items) => evaluator.coordinate(items[0]!, 'y'),
	POINTALONGPATH: onPath((path, [travel, offset, segment]) => {
		const { x, y } = path.point(travel ?? 0, offset, segment) ?? unsupported('unsupported-formula-path');
		return { kind: 'point', x: vsdNumber(x, UNIT_DRAWING), y: vsdNumber(y, UNIT_DRAWING) };
	}, 2),
	POW: numeric((a, b) => power(a!, b!)),
	RAD: numeric((a) => {
		const turned = kindOf(a!) === 'angle' ? a!.value : a!.value * (VSD_PI / 180);
		return vsdNumber(turned, UNIT_RADIANS);
	}),
	RECTSECT: numeric((w, h, x, y, option) => {
		const across = Math.abs(x!.value) * Math.abs(h!.value);
		const up = Math.abs(y!.value) * Math.abs(w!.value);
		if ((!x!.value && !y!.value) || (!w!.value && !h!.value)) return plain(0);
		const same = Math.abs(across - up) < TOLERANCE;
		// On a corner the option says which side counts.
		if (same ? Math.trunc(option!.value) === 1 : up > across) return plain(y!.value > 0 ? 2 : 4);
		return plain(x!.value > 0 ? 1 : 3);
	}),
	RED: (evaluator, items) => plain(evaluator.color(items[0]!).red),
	REF: () => fail(VSD_FORMULA_ERRORS.reference),
	REPLACE: (evaluator, items) => {
		const [text, from, count, next] = evaluator.values(items);
		const start = Math.trunc(numberOf(from!).value);
		const length = Math.trunc(numberOf(count!).value);
		if (start < 1 || length < 0) return failValue();
		const old = textOfValue(text!);
		return vsdText(old.slice(0, start - 1) + textOfValue(next!) + old.slice(start - 1 + length));
	},
	REPT: (evaluator, items) => {
		const [text, count] = evaluator.values(items);
		const times = Math.trunc(numberOf(count!).value);
		const value = textOfValue(text!);
		if (times < 0) return failValue();
		if (value.length * times > 32_000) return unsupported('formula-budget');
		return vsdText(value.repeat(times));
	},
	RGB: numeric((r, g, b) => rgb(r!.value, g!.value, b!.value)),
	RIGHT: (evaluator, items) => {
		const values = evaluator.values(items);
		const count = values[1] ? Math.trunc(numberOf(values[1]).value) : 1;
		const text = textOfValue(values[0]!);
		return vsdText(count < 0 ? text : text.slice(Math.max(0, text.length - count)));
	},
	ROUND: (evaluator, items) => {
		const [value, digits] = evaluator.values(items);
		return rounded(sizeOf(value!), numberOf(digits!), (amount) => Math.floor(amount + 0.5));
	},
	SAT: (evaluator, items) => plain(hslOf(evaluator.color(items[0]!))[1]),
	SATDIFF: (evaluator, items) => evaluator.colorDifference(items, 1),
	SECOND: datePart('second'),
	SEGMENTCOUNT: onPath((path) => plain(path.count), undefined, true),
	SETATREF: (evaluator, items) => (items.length === 1 && items[0]!.kind === 'cell' ? evaluator.run(items[0]!) : unsupported()),
	SETATREFEVAL: (evaluator, items) => evaluator.run(items[0]!),
	SETATREFEXPR: (evaluator, items) => (items[0] ? evaluator.run(items[0]) : plain(0)),
	SHADE: (evaluator, items) => evaluator.shift(items, 0, -1),
	/** Any pattern of the drawing's own has this number. */
	USE: (evaluator, items) => {
		evaluator.values(items);
		return plain(254);
	},
	/** The caller's own value while the first argument is 1. */
	USERUI: (evaluator, items) => {
		const [state, standard, own] = evaluator.values(items);
		return Math.trunc(numberOf(state!).value) === 1 ? own! : standard!;
	},
	TEXTHEIGHT: (evaluator, items) => evaluator.measure(items).height,
	TEXTWIDTH: (evaluator, items) => evaluator.measure(items).width,
	EVALTEXT: (evaluator, items) => {
		const [node] = items;
		if (node?.kind !== 'cell' || !isText(node)) {
			evaluator.values(items);
			return plain(0);
		}
		const run = evaluator.context.evaluateText ?? unsupported();
		return run(node.sheet) ?? plain(0);
	},
	SHAPETEXT: (evaluator, items) => {
		const [node] = items;
		if (node?.kind !== 'cell' || items.length > 1) return unsupported();
		return vsdText(evaluator.context.facts?.(node.sheet).text ?? unsupported());
	},
	SIGN: numeric((a, tolerance) => {
		const near = tolerance?.value ?? TOLERANCE;
		const value = Math.abs(a!.value) <= near ? 0 : Math.sign(a!.value);
		// The sign of an area has no power, which Visio cannot compare with a length.
		const like = !tolerance || isPlain(tolerance) || tolerance.power === a!.power;
		if (!like && VSD_AREA_UNITS.has(a!.unit)) return failValue();
		const unit = tolerance && a!.unit === UNIT_NUMBER ? tolerance.unit : a!.unit;
		return vsdNumber(value, unit, like ? a!.power : 1);
	}),
	SIN: unary(Math.sin),
	SINH: unary(Math.sinh),
	SQRT: (evaluator, items) => {
		const value = evaluator.run(items[0]!);
		if (value.kind === 'point') return fail(VSD_FORMULA_ERRORS.dimension);
		const a = numberOf(value);
		if (a.value < 0) return fail(VSD_FORMULA_ERRORS.number);
		if (isPlain(a)) return kept(a, Math.sqrt(a.value));
		if (a.power % 2) return fail(VSD_FORMULA_ERRORS.dimension);
		return raised(Math.sqrt(a.value), a.unit, a.power / 2);
	},
	STRSAME: (evaluator, items) => {
		const values = evaluator.values(items);
		const [a, b] = values.slice(0, 2).map(textOfValue) as [string, string];
		const ignoreCase = !!values[2] && truthOf(values[2]);
		return vsdBoolean(ignoreCase ? a.toLowerCase() === b.toLowerCase() : a === b);
	},
	SUBJECT: property('subject'),
	SUBSTITUTE: (evaluator, items) => substitute(evaluator.values(items)),
	SUM: (evaluator, items) => {
		const values = items
			.map((item) => evaluator.attempt(item))
			.reverse()
			.map((value) => numberOf(value))
			.reverse();
		return values.reduce((total, value) => arithmetic('+', total, value));
	},
	TAN: unary(Math.tan),
	TANH: unary(Math.tanh),
	THEMEGUARD: (evaluator, items) => evaluator.run(items[0]!),
	TIME: numeric((h, m, s) => {
		const part = (value: VsdNumberValue | undefined): number => Math.trunc(value!.value) & 0xffff;
		return vsdNumber(((part(h) * 3600 + part(m) * 60 + part(s)) % 86_400) / 86_400, UNIT_DATE);
	}),
	TIMEVALUE: (evaluator, items) => {
		const value = dateOf(evaluator.values(items)[0]!);
		return vsdNumber(value - Math.floor(value), UNIT_DATE);
	},
	TINT: (evaluator, items) => evaluator.shift(items, 0, 1),
	TITLE: property('title'),
	TONE: (evaluator, items) => evaluator.shift(items, -1, 0),
	TRIM: textual(([text]) => vsdText(text!.trim().replace(/ +/g, ' '))),
	TRUNC: (evaluator, items) => {
		const [value, digits] = evaluator.values(items);
		return rounded(sizeOf(value!), numberOf(digits!), Math.trunc);
	},
	TYPE: fact(({ type }) => type),
	TYPEDESC: fact(({ typeName }) => typeName),
	UNICHAR: numeric((a) => {
		const code = Math.trunc(a!.value) & 0xffff;
		return code ? vsdText(String.fromCharCode(code)) : failValue();
	}),
	UPPER: textual(([text]) => vsdText(text!.replace(/[^ß]+/g, (part) => part.toUpperCase()))),
	WEEKDAY: datePart('weekday'),
	YEAR: datePart('year'),
	DATA1: fact(({ data }) => data?.[0]),
	DATA2: fact(({ data }) => data?.[1]),
	DATA3: fact(({ data }) => data?.[2]),
	CALLTHIS: quiet,
	OPENGROUPWIN: quiet,
	OPENSHEETWIN: quiet,
	OPENTEXTWIN: quiet,
	RUNADDON: quiet,
	MASTERNAME: fact(({ masterName }) => masterName),
	...Object.fromEntries(
		[
			'DOCMD',
			'DOOLEVERB',
			'GOTOPAGE',
			'HELP',
			'HYPERLINK',
			'OPENFILE',
			'PLAYSOUND',
			'QUEUEMARKEREVENT',
			'RUNADDONWARGS',
			'RUNMACRO',
			'SETF',
		].map((name) => [name, action]),
	),
	_MARKER: numeric((value) => plain(value!.value)),
};

/** Whether this library knows how Visio calculates a function. */
export function canEvaluateVsdFunction(name: string): boolean {
	return name === 'IF' || name === 'AND' || name === 'OR' || Object.hasOwn(FUNCTIONS, name);
}

/** Text of a value in a picture, as `FORMAT` gives it. */
export function formatVsdValue(value: VsdFormulaValue, picture: string): string {
	if (!picture) return '';
	const numbered = /^esc\((\d+)\)$/.exec(picture);
	if (value.kind === 'text') {
		if (numbered) return value.value;
		// A text that is a number is written as one.
		const number = /[0#]/.test(picture.replace(/"[^"]*"/g, '')) ? parseVsdNumberText(value.value) : undefined;
		if (number) return formatVsdValue(number, picture);
		let output = '';
		for (const [part, quoted, mark] of picture.matchAll(/"([^"]*)"|@([+-]?)|./g)) {
			if (quoted !== undefined) output += quoted;
			else if (part === ' ') output += ' ';
			else if (mark === undefined) return unsupported('unsupported-formula-picture');
			else output += mark === '+' ? value.value.toUpperCase() : mark === '-' ? value.value.toLowerCase() : value.value;
		}
		return output;
	}
	const { locale } = vsdFormulaSettings();
	if ((value.kind === 'boolean' || value.kind === 'color') && /^@[+-]?$/.test(picture)) {
		return formatVsdValue(vsdText(textOfValue(value)), picture);
	}
	if (value.kind === 'point' && /^@[+-]?$/.test(picture)) {
		const text = `PNT(${formatVsdValue(value.x, '@')},${formatVsdValue(value.y, '@')})`;
		return picture === '@+' ? text.toUpperCase() : picture === '@-' ? text.toLowerCase() : text;
	}
	const amount = numberOf(value);
	const kind = amount.power === 1 ? kindOf(amount) : '';
	if ((kind === 'date' || value.kind === 'currency') && (numbered || /^@[+-]?$/.test(picture))) {
		if (!locale) return unsupported('unsupported-formula-picture');
		const text = textOfValue(value);
		return picture === '@+' ? text.toUpperCase() : picture === '@-' ? text.toLowerCase() : text;
	}
	const bare = picture.replace(/"[^"]*"|'[^']*'|\\./g, '');
	const isNumber = /[#0]/.test(bare);
	if (isNumber && value.kind === 'number' && amount.unit === UNIT_NUMBER && /[eE]/.test(bare.replace(/0E\+0/g, ''))) {
		return bare.includes(';') ? unsupported('unsupported-formula-picture') : failValue();
	}
	if (!numbered && !isNumber && (kind === 'date' || /^[dMyhHmsCcT]/.test(picture) || /\[([hmsdw])\1?\]/i.test(bare))) {
		if (amount.value < 0) return failValue();
		return formatDate(amount.value, picture, locale) ?? unsupported('unsupported-formula-picture');
	}
	if (value.kind === 'currency') {
		// The unit of an amount is its currency; a dollar sign in the picture is left out.
		const own = locale?.currency;
		if (/[uU]/.test(picture) && !own) return unsupported('locale-dependent-formula');
		let units = 0;
		picture = picture.replace(/"[^"]*"|\$|u+|U+|;/g, (part) => {
			if (part[0] === '"') return part;
			// Each form of the picture has a place for the unit of its own.
			if (part === ';') units = 0;
			if (part === ';') return part;
			if (part === '$') return '';
			if (units++) return '';
			// `uu` writes the full name of the currency.
			if (part.length !== 1 && part.length !== 3) return unsupported('unsupported-formula-picture');
			const unit = own && value.code === own.code && part.length === 1 ? own.symbol : value.code;
			return `"${part[0] === 'u' ? unit.toLowerCase() : unit.toUpperCase()}"`;
		});
	}
	const output = numbered ? formatVsdEscape(amount, Number(numbered[1])) : formatVsdPicture(amount, picture);
	return output ?? unsupported('unsupported-formula-picture');
}

class Evaluator {
	#steps = 0;

	constructor(readonly context: VsdFormulaContext) {}

	run(node: VsdFormulaNode): VsdFormulaValue {
		if (++this.#steps > 20_000) return unsupported('formula-budget');
		switch (node.kind) {
			case 'number':
				return vsdNumber(node.value, node.unit, node.power ?? 1);
			case 'boolean':
				return vsdBoolean(node.value);
			case 'text':
				return vsdText(node.value);
			case 'missing':
				return plain(0);
			case 'cell': {
				if (node.byName) return unsupported('unsupported-formula-function');
				const value = this.context.read(node);
				if (value.kind === 'error') throw new VsdFormulaFailure(value.code);
				return value;
			}
			case 'group':
				return this.run(node.operand);
			case 'negate': {
				const value = numberOf(this.run(node.operand));
				return kept(value, -value.value);
			}
			case 'points':
			case 'sheet':
				return unsupported('unsupported-formula-token');
			case 'binary':
				return this.#binary(node);
			case 'call':
				break;
		}
		const items = node.arguments;
		if (node.name === 'IF') return this.run(items[truthOf(this.run(items[0]!)) ? 1 : 2]!);
		if (node.name === 'AND' || node.name === 'OR') {
			const stop = node.name === 'OR';
			for (const item of items) if (truthOf(this.run(item)) === stop) return vsdBoolean(stop);
			return vsdBoolean(!stop);
		}
		const call = Object.hasOwn(FUNCTIONS, node.name) ? FUNCTIONS[node.name] : undefined;
		return call ? call(this, items) : unsupported();
	}

	/** Whether a value comes from constants and operators alone. Functions and cells give other numbers. */
	#written(node: VsdFormulaNode): boolean {
		switch (node.kind) {
			case 'number':
			case 'boolean':
				return true;
			case 'group':
			case 'negate':
				return this.#written(node.operand);
			case 'binary':
				return node.operator !== '&' && this.#written(node.left) && this.#written(node.right);
			case 'call':
				if (node.name === 'IF') return this.#written(node.arguments[truthOf(this.run(node.arguments[0]!)) ? 1 : 2]!);
				return (node.name === 'AND' || node.name === 'OR') && node.arguments.every((item) => this.#written(item));
			default:
				return false;
		}
	}

	#binary({ operator, left, right }: Extract<VsdFormulaNode, { kind: 'binary' }>): VsdFormulaValue {
		const [a, b] = this.values([left, right]) as [VsdFormulaValue, VsdFormulaValue];
		if (operator === '&') return vsdText(textOfValue(a) + textOfValue(b));
		if (/[<=>]/.test(operator)) return vsdBoolean(compare(operator, a, b));
		if ((a.kind === 'currency' || b.kind === 'currency') && operator !== '^') {
			// An amount without a currency takes that of the other one.
			const codes = new Set([a, b].flatMap((value) => (value.kind === 'currency' && value.code !== NO_CURRENCY ? [value.code] : [])));
			if (codes.size > 1) return failValue();
			if (operator === '/' && b.kind === 'point') return fail(VSD_FORMULA_ERRORS.divideByZero);
			// Both sides are made into money first.
			const part = (item: VsdFormulaValue): VsdNumberValue =>
				vsdNumber(vsdCurrencyAmount(numberOf(item).value) ?? unsupported('unsupported-formula-number'));
			const { value } = arithmetic(operator, part(a), part(b));
			const [code = NO_CURRENCY] = codes;
			const share = operator === '/' && a.kind === 'currency' && b.kind === 'currency' && a.code === b.code;
			return money(value, share ? NO_CURRENCY : code);
		}
		const written = operator === '/' && isWritten(right) && this.#written(left);
		return arithmetic(operator, sizeOf(a), sizeOf(b), written);
	}

	/** Size of a sheet's text in lines that are as long as the second argument allows. */
	measure([node, limit]: readonly VsdFormulaNode[]): Record<'width' | 'height', VsdNumberValue> {
		const { measure } = this.context;
		if (!measure || node?.kind !== 'cell' || !isText(node)) return unsupported();
		const most = limit && numberOf(this.values([limit])[0]!).value;
		const size = measure(node.sheet, most) ?? unsupported();
		return { width: vsdNumber(size.width, UNIT_INCH_FRACTION), height: vsdNumber(size.height, UNIT_INCH_FRACTION) };
	}

	/** A value, or the error in its place. */
	attempt(node: VsdFormulaNode): VsdFormulaValue {
		try {
			return this.run(node);
		} catch (error) {
			if (error instanceof VsdFormulaFailure) return { kind: 'error', code: error.code };
			throw error;
		}
	}

	/** Every argument; of several errors the last one counts. */
	values(nodes: readonly VsdFormulaNode[]): VsdFormulaValue[] {
		const values = nodes.map((node) => this.attempt(node));
		const error = [...values].reverse().find((value) => value.kind === 'error');
		if (error?.kind === 'error') throw new VsdFormulaFailure(error.code);
		return values;
	}

	numbers(nodes: readonly VsdFormulaNode[]): VsdNumberValue[] {
		return this.values(nodes).map((value) => numberOf(value));
	}

	whole(items: readonly VsdFormulaNode[], round: (value: number) => number): VsdFormulaValue {
		const value = this.run(items[0]!);
		return whole(sizeOf(value), round);
	}

	step(items: readonly VsdFormulaNode[], up: boolean): VsdFormulaValue {
		const values = this.values(items);
		if (values[1]?.kind === 'point') return failValue();
		const [value, step] = values.map(sizeOf);
		return multiple(value!, step, up);
	}

	coordinate(node: VsdFormulaNode, axis: 'x' | 'y'): VsdFormulaValue {
		const value = this.run(node);
		if (value.kind === 'point') return value[axis];
		const { value: amount, unit } = numberOf(value);
		// Only whole numbers that are written out count as lengths.
		const whole = node.kind === 'number' && Number.isInteger(amount) && amount >= 0 && amount <= 0xffff;
		const drawing = value.kind !== 'number' || (unit === UNIT_NUMBER && whole);
		return vsdNumber(amount, drawing ? UNIT_DRAWING : unit);
	}

	color(node: VsdFormulaNode): VsdRgb {
		const value = this.run(node);
		if (value.kind === 'color') return value;
		if (value.kind === 'text') {
			const parts = /^\s*RGB\((\d+),\s*(\d+),\s*(\d+)\)\s*$/i.exec(value.value);
			if (parts) return rgb(Number(parts[1]), Number(parts[2]), Number(parts[3])) as VsdRgb & VsdFormulaValue;
		}
		return this.context.color?.(Math.trunc(numberOf(value).value)) ?? unsupported('unsupported-formula-color');
	}

	colorDifference([a, b]: readonly VsdFormulaNode[], part: 0 | 1 | 2): VsdFormulaValue {
		return plain(hslOf(this.color(a!))[part] - hslOf(this.color(b!))[part]);
	}

	shift(items: readonly VsdFormulaNode[], saturation: number, luminosity: number): VsdFormulaValue {
		const by = Math.trunc(numberOf(this.run(items[1]!)).value);
		return colorValue(shiftHsl(this.color(items[0]!), saturation * by, luminosity * by));
	}

	lightness(items: readonly VsdFormulaNode[], light: boolean): VsdFormulaValue {
		const percent = Math.trunc(numberOf(this.run(items[1]!)).value);
		if (percent < 0) return unsupported();
		const next = scaleLightness(this.color(items[0]!), Math.min(100, percent) / 100, light);
		return next ? colorValue(next) : unsupported('unsupported-formula-color');
	}

	exists(items: readonly VsdFormulaNode[], local: boolean): VsdFormulaValue {
		const [node] = items;
		if (node?.kind !== 'cell') return vsdBoolean(false);
		return vsdBoolean(this.context.exists?.(node, local) ?? unsupported());
	}

	/** `LOCTOLOC(point, from, to)` between the sheets of two cells. */
	movePoint(items: readonly VsdFormulaNode[]): VsdFormulaValue {
		const value = this.run(items[0]!);
		const [, from, to] = items;
		if (value.kind !== 'point' || from?.kind !== 'cell' || to?.kind !== 'cell') return failValue();
		const { toPage, fromPage } = this.context;
		if (!toPage || !fromPage) return unsupported();
		const [px, py] = toPage(from.sheet, value.x.value, value.y.value);
		const [x, y] = fromPage(to.sheet, px, py);
		return { kind: 'point', x: vsdNumber(x, value.x.unit), y: vsdNumber(y, value.y.unit) };
	}

	moveAngle(items: readonly VsdFormulaNode[], local: boolean): VsdFormulaValue {
		const value = numberOf(this.run(items[0]!)).value;
		const [, from, to] = items;
		if (from?.kind !== 'cell' || to?.kind !== 'cell') return failValue();
		const { toPage, fromPage } = this.context;
		if (!toPage || !fromPage || !local) return unsupported();
		const point = toPage(from.sheet, 0, 0);
		const turned = value + point[2] - -fromPage(to.sheet, 0, 0)[2];
		return angle(Math.atan2(Math.sin(turned), Math.cos(turned)));
	}
}

/** Result of a formula; a failed one gives the error that the cell shows. */
export function evaluateVsdFormulaNode(node: VsdFormulaNode, context: VsdFormulaContext): VsdFormulaValue {
	return new Evaluator(context).attempt(node);
}
