/** Number pictures of the ShapeSheet function `FORMAT`, such as `0.00 u` or `# #/8 u`. */
import { splitVsdAngle, splitVsdPair, VSD_AREA_UNITS, VSD_UNIT_PAIRS, VSD_UNITS } from './vsd-formula-names.js';
import { failValue, UNIT_DATE, UNIT_FEET_INCHES, UNIT_MINUTES, UNIT_NUMBER, UNIT_PERCENT, type VsdNumberValue } from './vsd-formula-value.js';

/** Names of the units that `uu` writes. */
const LONG_NAMES: Readonly<Record<string, string>> = {
	in: 'inches',
	ft: 'feet',
	yd: 'yards',
	mi: 'miles',
	mm: 'millimeters',
	cm: 'centimeters',
	m: 'meters',
	km: 'kilometers',
	pt: 'points',
	p: 'picas',
	c: 'ciceros',
	d: 'didots',
	deg: 'degrees',
	rad: 'radians',
	ha: 'hectares',
	ew: 'eweek',
	ed: 'eday',
	eh: 'ehour',
	em: 'eminute',
	es: 'esecond',
	date: 'date/time',
};

/** A unit as `u`, `uu` or `uuu` writes it. */
function unitText(unit: number, form = 1): string {
	if (unit === UNIT_NUMBER || (unit === UNIT_DATE && form === 1)) return '';
	const { name } = VSD_UNITS.get(unit)!;
	if (name === '%' || (form === 3 && name !== 'acre')) return name;
	if (form === 2 && LONG_NAMES[name]) return LONG_NAMES[name];
	if (name === 'acre') return form === 3 ? 'acre' : 'acres';
	return /^[pcd]$/.test(name) ? name : `${name}.`;
}

/** Units of length whose squares have a name. */
const SQUARES = new Set([0x3f, 0x40, 0x41, 0x42, 0x44, 0x45, 0x46, 0x47, 0x48, 0x49, 0x4b]);

/** A number in the unit that it is shown in, and that unit in the form of `u`, `uu` or `uuu`. */
interface VsdShownNumber {
	readonly size: number;
	unit(form: number): string;
}

function shownNumber({ value, unit, power }: VsdNumberValue): VsdShownNumber | undefined {
	const area = VSD_AREA_UNITS.get(unit);
	if (area && power !== 2) return undefined;
	const raise = power === 1 || area ? '' : `^${power}`;
	const size = unit === UNIT_PERCENT && power === 1 ? Math.abs(value) * 100 : Math.abs(value) / (area ?? VSD_UNITS.get(unit)!.size ** power);
	return {
		size,
		unit(form) {
			const name = unitText(unit, form);
			// The number of a day squared.
			if (unit === UNIT_DATE && form === 1) return '';
			if (form === 1 || power !== 2 || !raise || !SQUARES.has(unit)) return name + raise;
			return form === 3 ? `sq ${name}` : `sq. ${unitText(unit)}`;
		},
	};
}

const ANGLE_MARKS = ['°', "'", '"'];
const ANGLE_NAMES = ['degrees', 'minutes', 'seconds'];

/** Text of a value in two units or of an angle with minutes: `2 ft. 7.5 in.`. The mask is for the last part. */
function formatParts({ value, unit }: VsdNumberValue, picture: string): string | undefined {
	const match = /^((?:"[^"]*")*)([0#][0#,]*(?:\.[0#]+)?|0\/\d+)(-(?=[uU])| *)([uU]{0,3})( [uU]{1,3})?$/.exec(picture);
	if (!match) return undefined;
	const [, quoted = '', mask = '', between = '', letters = '', again] = match;
	const form = letters.length;
	const space = between === '-' ? '' : between;
	const pair = VSD_UNIT_PAIRS.get(unit);
	if (new Set(letters).size > 1 || (space && !form)) return undefined;
	const places = (mask.split('.')[1] ?? '').length;
	const written = (size: number): string | undefined =>
		mask.includes('/') ? eighths(size, Number(mask.slice(2))) : digits(size, mask);
	const scale = 10 ** places;
	const full = (size: number, most: number): boolean =>
		!mask.includes('/') && Math.floor(size * scale + 0.5 + 1e-9) / scale >= most;
	let negative = value < 0;
	let sizes: readonly number[];
	let names: readonly string[];
	if (pair) {
		let { whole, part } = splitVsdPair(value, unit);
		if (full(part, 12)) {
			// Below zero, Visio counts up instead of down.
			if (value < 0 && !whole) return undefined;
			whole += value < 0 ? -1 : 1;
			negative &&= whole > 0;
			part = 0;
		}
		sizes = [whole, part];
		// The points of a pica and the didots of a cicero only have a name when it is written in full.
		names = !form ? ['', ''] : [unitText(pair.whole, form), form === 1 && unit !== UNIT_FEET_INCHES ? '' : unitText(pair.part, form)];
	} else {
		let { degrees, minutes, seconds } = splitVsdAngle(value);
		if (full(seconds, 60)) {
			({ degrees, minutes } = splitVsdAngle(((degrees * 60 + minutes + 1.5) / 60) * VSD_UNITS.get(UNIT_MINUTES)!.size));
			seconds = 0;
		}
		sizes = [degrees, minutes, seconds];
		names = form === 2 ? ANGLE_NAMES : form ? ANGLE_MARKS : ['', '', ''];
	}
	if (!space && form > 1) return undefined;
	const last = sizes.length - 1;
	// Eighths that fill up a whole have been seen in two forms.
	if (mask.includes('/') && sizes[last]! % 1 >= 1 - 0.5 / Number(mask.slice(2))) return undefined;
	const parts = sizes.map((size, at) => (at < last ? `${size || (mask.startsWith('#') ? '' : 0)}` : written(size)));
	if (parts[last] === undefined || (!form && !parts[last] && sizes[last])) return undefined;
	const text = parts
		.map((part, at) => {
			const name = names[at]!;
			return part + (name && space + (letters[0] === 'U' ? name.toUpperCase() : name));
		})
		// A mask that begins with `#` leaves out what is zero, but not all of it.
		.filter((_, at) => sizes[at] || !mask.startsWith('#') || (!at && !sizes.some(Boolean)))
		.join(pair && unit !== UNIT_FEET_INCHES && form ? space : space || ' ');
	return `${quoted.replaceAll('"', '')}${negative ? '-' : ''}${text}${again ? ' ' : ''}`;
}

/** `0/8`: the whole number in eighths, which stay as they are when they are rounded up to a whole. */
function eighths(size: number, by: number): string | undefined {
	if (!by) return undefined;
	const main = Math.floor(size + 1e-7);
	const count = Math.floor(Math.max(0, size - main) * by + 0.5 + 1e-9);
	if (count) return `${main * by + count}/${by}`;
	return main ? `${main}/1` : '0';
}

/** A whole number; halves are rounded up. */
const roundedHalf = (value: number): number => Math.floor(value + (0.5 + 1e-9));

/** Digits of a number for a mask of `0` and `#`, with `,` between thousands. */
function digits(value: number, mask: string): string | undefined {
	const [left = '', right = '', ...more] = mask.split('.');
	if (more.length || /,/.test(right) || left.endsWith(',')) return undefined;
	const places = right.length;
	const least = (left.match(/0/g) ?? []).length;
	const scale = 10 ** places;
	const amount = roundedHalf(value * scale) / scale;
	if (!Number.isFinite(amount)) return undefined;
	const [whole = '', part = ''] = amount < 1e21 ? amount.toFixed(places).split('.') : [`${BigInt(amount)}`, '0'.repeat(places)];
	let shown = whole === '0' ? '' : whole;
	shown = shown.padStart(least, '0');
	if (left.includes(',')) shown = shown.replace(/\B(?=(\d{3})+$)/g, ',');
	let kept = part;
	for (let i = places - 1; i >= 0 && right[i] === '#' && kept.endsWith('0'); i--) kept = kept.slice(0, -1);
	return kept ? `${shown}.${kept}` : shown;
}

/** Most digits below the line of a fraction for which one can be the nearest. */
const MAX_BOTTOM = 4;
/** A number with a fraction. Eighths stay eighths. */
function fraction(value: number, wholeForm: string, top: string, bottom: string): string | undefined {
	const fixed = /^\d+$/.test(bottom) && Number(bottom) > 0 ? Number(bottom) : undefined;
	if (!fixed && !/^#+$/.test(bottom)) return undefined;
	// With more digits there are always others as near, and going through them all takes ever longer.
	if (!fixed && bottom.length > MAX_BOTTOM && value % 1) return undefined;
	// A comma before the first digit does not part thousands here.
	const whole = wholeForm.replace(/^,+/, '');
	const main = Math.floor(value);
	const rest = value - main;
	let best: readonly [number, number] = [0, 1];
	if (fixed) best = [Math.round(rest * fixed), fixed];
	else {
		let error = Infinity;
		let isEven = false;
		for (let under = 1; under < 10 ** Math.min(bottom.length, MAX_BOTTOM); under++) {
			const over = Math.round(rest * under);
			const next = Math.abs(over / under - rest);
			// Of two fractions that are equally near sometimes the first is taken and sometimes the second.
			if (next < error - 1e-5) [best, error, isEven] = [[over, under], next, false];
			else if (next < error + 1e-5 && over * best[1] !== best[0] * under) isEven = true;
		}
		if (isEven) return undefined;
	}
	let [over, under] = best;
	// Between nothing and the smallest fraction rounding decides.
	if (!fixed && [rest, 1 - rest].some((part) => Math.abs(part - 0.5 / (10 ** bottom.length - 1)) < 1e-5)) return undefined;
	for (let by = fixed ? 1 : under; by > 1; by--) {
		if (over % by || under % by) continue;
		over /= by;
		under /= by;
	}
	const total = main + (over === under ? 1 : 0);
	if (!over || over === under) return digits(total, whole);
	const lead = digits(total, whole);
	if (lead === undefined || !top) return undefined;
	return `${lead} ${over}/${under}`;
}

/** A number in a format for text: four decimal places as long as fourteen digits are enough for them. Undefined
 * where the last bit of the number decides how it is rounded and that bit is not sure, as after a conversion. */
function textDigits(value: number, isConverted: boolean): string | undefined {
	const places = 4;
	const most = 14;
	if (!value) return '0.0000';
	const power = Number(value.toExponential(most).split('e')[1]);
	const kept = Math.max(0, Math.min(places, most - 1 - power));
	const scale = 10 ** kept;
	const scaled = value * scale;
	const nearHalf = Math.abs((scaled % 1) - 0.5);
	const isRough = scaled >= 1e13;
	if ((isRough || (isConverted && nearHalf > 0)) && power < most && nearHalf < scaled * 2 ** -50) return undefined;
	const rounded = roundedHalf(scaled);
	if (!rounded) return '0';
	if (power < most && (kept || rounded < 10 ** most)) {
		const text = `${rounded}`.padStart(kept + 1, '0');
		return `${text.slice(0, text.length - kept)}.${kept ? text.slice(-kept) : ''}`;
	}
	// Larger numbers have a power of ten, and the digits beyond the places are cut off.
	const [main = '', by = ''] = (power > most ? value : roundedHalf(value / 10) * 10).toExponential(most).split('e');
	return `${main.slice(0, places + 2)}e${Number(by)}`;
}

/** Characters that Visio leaves out of a picture with digits. A number without a unit is written by rules of its
 * own, in which `.` counts. */
const LEFT_OUT = /^[^0#uU"'\\@/]/;
const LEFT_OUT_PLAIN = /^[^0#uU"'\\@/.]/;

/** The forms of a picture for numbers above, below and equal to zero. */
const formsOf = (picture: string): string[] => {
	const forms = [''];
	for (const [part] of picture.matchAll(/"[^"]*"|'[^']*'|\\.|[^]/g)) {
		if (part === ';') forms.push('');
		else forms[forms.length - 1] += part;
	}
	return forms;
};

/** Text of a number; undefined for a picture whose result is not known for certain. */
export function formatVsdPicture(value: VsdNumberValue, picture: string): string | undefined {
	const { value: shown } = value;
	const [first = '', below = '', zero = ''] = formsOf(picture);
	if (first === picture) return formatForm(value, picture);
	// The form for numbers below zero has no sign but the ones that it writes itself.
	const own = shown < 0 ? below : shown ? '' : zero;
	if (!own) return first ? formatOneOf(value, first) : '';
	return formatOneOf({ ...value, value: Math.abs(shown) }, own);
}

/** A number with an exponent. Visio rounds the 17 digits that it has of a number, and halves upwards. */
function scientific(size: number, places: number): string {
	const exact = size.toExponential(16);
	const isHalf = places < 16 && /^50*$/.test(exact.split('e')[0]!.replace('.', '').slice(places + 1));
	return isHalf ? (size * (1 + 1e-15)).toExponential(places) : size.toExponential(places);
}

/** Text of a number in one of the forms of a picture. */
function formatOneOf(value: VsdNumberValue, form: string): string | undefined {
	const bare = form.replace(/"[^"]*"|'[^']*'|\\./g, '');
	const hasDigits = /[0#]/.test(bare);
	// Letters without digits are those of dates.
	if (!hasDigits && /[a-tv-z/]/i.test(bare)) return undefined;
	// A lone `E` in the form of a number without a unit is an error; beside a whole exponent samples differed.
	if (hasDigits && value.unit === UNIT_NUMBER && /E/i.test(bare.replace(/0E\+0/g, ''))) return /E[+-]/.test(bare) ? undefined : failValue();
	const others = bare.replace(FRACTION, '');
	if (others !== bare && /[.E]/i.test(others)) return failValue();
	if (others !== bare && others.includes('/')) return undefined;
	return formatForm(value, form, true);
}
const FRACTION = /[0#,]+ #+\/(?:#+|\d+)|0\/\d+/;

/** Text of a number in a picture with one form, or in one of several. */
function formatForm(value: VsdNumberValue, picture: string, isOneOf = false): string | undefined {
	if (/^@[+-]?$/.test(picture)) {
		const own = VSD_UNIT_PAIRS.has(value.unit) || value.unit === UNIT_MINUTES ? undefined : shownNumber(value);
		const unit = own?.unit(1);
		const digitsOfText = own && textDigits(own.size, value.unit !== UNIT_NUMBER);
		if (own && digitsOfText === undefined) return undefined;
		const text = own
			? `${value.value < 0 && digitsOfText !== '0' ? '-' : ''}${digitsOfText}${unit && value.unit !== UNIT_PERCENT ? ' ' : ''}${unit}`
			: formatForm(value, '0.0000 u')?.trimEnd();
		return picture === '@+' ? text?.toUpperCase() : picture === '@-' ? text?.toLowerCase() : text;
	}
	if (VSD_UNIT_PAIRS.has(value.unit) || value.unit === UNIT_MINUTES) {
		return value.power === 1 ? formatParts(value, picture) : undefined;
	}
	const number = shownNumber(value);
	if (!number) return undefined;
	const { value: shown } = value;
	const { size } = number;
	let output = '';
	let numbers = 0;
	let units = 0;
	let rest = picture;
	while (rest) {
		const quoted = /^"([^"]*)"|^'([^']*)'/.exec(rest);
		const parts = /^([0#,]+) (#+)\/(#+|\d+)/.exec(rest);
		const over = /^0\/(\d+)/.exec(rest);
		const power = /^(0(?:\.0+)?)E\+(0+)/.exec(rest);
		const mask = /^[0#][0#,]*(?:\.[0#]+)?/.exec(rest);
		let length = 1;
		if (quoted) {
			output += quoted[1] ?? quoted[2];
			({ length } = quoted[0]);
		} else if (parts ?? over ?? power ?? mask) {
			if (numbers++) return undefined;
			let text: string | undefined;
			if (parts) text = fraction(size, parts[1]!, parts[2]!, parts[3]!);
			else if (over) text = eighths(size, Number(over[1]));
			else if (power) {
				const places = (power[1]!.split('.')[1] ?? '').length;
				const [main = '', by = '0'] = scientific(size, places).split('e');
				const exponent = `${Math.abs(Number(by))}`.padStart(power[2]!.length, '0');
				text = `${main}E${Number(by) < 0 ? '-' : '+'}${exponent}`;
			} else text = digits(size, mask![0]);
			if (text === undefined) return undefined;
			// The sign goes in front of everything that is written.
			output += shown < 0 && /[1-9]/.test(text) ? text.replace(/^ ?/, '$&-') : text;
			({ length } = (parts ?? over ?? power ?? mask)![0]);
			// A dash after the number is left out.
			if (/^-[uU"]/.test(rest.slice(length))) length++;
		} else if (/^[uU]/.test(rest)) {
			({ length } = /^[uU]{1,3}/.exec(rest)![0]);
			// Only the first place for the unit is filled.
			const unit = units++ ? '' : number.unit(length);
			output += rest[0] === 'U' ? unit.toUpperCase() : unit;
		} else if (rest[0] === ' ') output += rest[0];
		// Only a number without a unit keeps the sign.
		else if (rest[0] === '$') output += value.unit === UNIT_NUMBER || (isOneOf && rest === picture && !/[0#]/.test(picture)) ? rest[0] : '';
		else if (rest[0] === '\\' && rest[1]) {
			output += rest[1];
			length = 2;
		} else if (!(value.unit === UNIT_NUMBER ? LEFT_OUT_PLAIN : LEFT_OUT).test(rest)) return undefined;
		rest = rest.slice(length);
	}
	return numbers || isOneOf ? output : undefined;
}

const FIRST_DATE_PICTURE = 20;
/** Pictures of the numbered formats 20 to 81 that text fields use; Visio calls them `visFmt...`. */
const DATE_PICTURES: readonly string[] = [
	'ddddd',
	'dddddd',
	'M/d/y',
	'MM/dd/yy',
	'MMM d, yyyy',
	'MMMM d, yyyy',
	'd/M/YY',
	'dd/MM/yy',
	'd MMM, yyyy',
	'd MMMM, yyyy',
	'T',
	'h:mm',
	'hh:mm',
	'H:mm',
	'HH:mm',
	'h:mm tt',
	'hh:mm tt',
	'@',
	'@-',
	'@+',
	"ggg_je_j'年'M'月'd'日 'ww_j",
	"yyyy'年'M'月'd'日 'ww_j",
	"ggg_je_j'年'M'月'd'日'",
	"yyyy'年'M'月'd'日'",
	'yyyy/M/d',
	'yy/MM/dd',
	't_j h:mm',
	't_j h:mm',
	"t_j hh'時'm'分'",
	"HH'時'm'分'",
	"ggg_cE_c'年'MMMM_c'月'D_c'日'",
	"gg_cE_c'年'MMMM_c'月'D_c'日'",
	"nn_c'年'M'月'd'日 'w_c",
	"nn_c'年'M'月'd'日'",
	"ggg_je_j'年'M'月'd'日 'ww_j",
	"yyyy'年'M'月'd'日 'ww_j",
	"ggg_je_j'年'M'月'd'日'",
	"yyyy'年'M'月'd'日'",
	"e_c'年'MMMM_c'月'D_c'日 'w_c",
	"e_c'年'MMMM_c'月'D_c'日'",
	"ggg_ke_k'년'M'월'd'일 'w_k",
	"yyyy'년'M'월'd'일 'w_k",
	"ggg_ke_k'년'M'월'd'일'",
	"yyyy'년'M'월'd'일'",
	'yyyy-M-d',
	'yy-MM-dd',
	't_c h:mm',
	't_k h:mm',
	"t_j h'時'm'分'",
	"HH'時'm'分'",
	"t_c h'時'm'分'",
	"HH'時'm'分'",
	"t_k h'시'm'분'",
	"HH'시'm'분'",
	'h:mm tt_e',
	'hh:mm tt_e',
	"yyyy'年'M'月'd'日'",
	"yyyy' 'MM' 'dd",
	"w_s' 'yyyy' 'MM' 'dd",
	"w_s' 'yyyy'年'M'月'd'日'",
	't_s h:mm',
	't_s hh:mm',
];
const LAST_NUMBERED = 130;

/** Result of `FIELDPICTURE`; undefined where it is not known. */
export function vsdFieldPicture(number: number): string | undefined {
	if (number < 0 || number > LAST_NUMBERED) return undefined;
	if (number < FIRST_DATE_PICTURE - 1) return `esc(${number})`;
	if (number === FIRST_DATE_PICTURE - 1) return '';
	return DATE_PICTURES[number - FIRST_DATE_PICTURE] ?? '0';
}

/** Text of a number in one of the formats 0 to 18, which `FIELDPICTURE` calls `esc(n)`. */
export function formatVsdEscape(value: VsdNumberValue, number: number): string | undefined {
	const { value: amount, power } = value;
	if (VSD_UNIT_PAIRS.has(value.unit) || value.unit === UNIT_MINUTES || power !== 1) return undefined;
	const sign = amount < 0 ? '-' : '';
	const size = Math.abs(amount);
	const plain = (count: number, mask: string): string | undefined => {
		const text = digits(count, mask);
		return text && (/[1-9]/.test(text) ? sign : '') + text;
	};
	if (number < 10) {
		const mask = number < 2 ? '0.####' : `0.${'0'.repeat((number >>> 1) - 1)}`.replace(/\.$/, '');
		const text = plain(size / VSD_UNITS.get(value.unit)!.size, mask);
		return text && text + (number % 2 ? unitSuffix(value) : '');
	}
	if (number === 11) return plain(size, '0.####')?.concat(' rad.');
	if (number === 12) return plain((size * 180) / Math.PI, '0.00')?.concat(' deg.');
	if (number === 10 || number === 13 || number === 14) {
		const feet = Math.floor(size / 12 + 1e-9);
		const rest = Math.max(0, size - feet * 12);
		const inches =
			number === 10 ? digits(rest, '0.###') : fraction(rest, '#', '#', '#'.repeat(number - 12));
		return inches && `${sign}${feet}' ${inches}"`;
	}
	const mask = number < 17 ? '#' : '##';
	const text = fraction(size / VSD_UNITS.get(value.unit)!.size, '#', mask, mask);
	return text && (text === '0' ? '' : sign) + text + (number % 2 ? '' : unitSuffix(value));
}

/** The unit behind a number; a percent sign follows it directly. */
function unitSuffix(value: VsdNumberValue): string {
	const unit = unitText(value.unit);
	return unit && (unit === '%' ? unit : ` ${unit}`);
}
