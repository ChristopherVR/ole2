/**
 * Text forms of field results: the `\#` number pictures, `\@` date pictures
 * and `\*` general formats of [ECMA-376] part 1, 17.16.4, with the spacing and
 * rounding Word 16 gives them.
 *
 * @module doc-field-format
 */

/** A result this package does not work out; the message is the reason. */
export class FieldValueError extends Error {}
export const skip = (reason: string): never => { throw new FieldValueError(reason); };

/** Round half away from zero on the decimal value, so 2.675 to two places is 2.68. */
export function roundTo(value: number, places: number): number {
	if (!Number.isFinite(value)) return skip('formula-error');
	const at = Math.min(Math.max(places, -300), 15);
	const [digits, exponent = '0'] = Math.abs(value).toString().split('e') as [string, string?];
	const scaled = Math.round(Number(`${digits}e${Number(exponent) + at}`));
	const [d, e = '0'] = scaled.toString().split('e') as [string, string?];
	return Math.sign(value) * Number(`${d}e${Number(e) - at}`) || 0;
}

/** Digits of a number without an exponent. */
function plain(value: number, places: number): { whole: string; fraction: string } {
	const text = roundTo(Math.abs(value), places);
	if (text >= 1e21) return skip('formula-error');
	const [whole = '0', fraction = ''] = text.toFixed(Math.max(0, Math.min(places, 15))).split('.');
	return { whole, fraction };
}

const group = (digits: string) => digits.replaceAll(/\B(?=(\d{3})+$)/gu, ',');

export interface NumberLook {
	/** Decimal places the operands had. */
	readonly places: number;
	readonly comma: boolean;
	readonly currency: string | undefined;
	readonly parentheses: boolean;
}

/** A number without a picture: it follows the numbers it was worked out from. */
export function defaultNumber(value: number, look: NumberLook): string {
	const { whole, fraction } = plain(value, look.currency ? 2 : look.places || 2);
	const digits = look.comma || look.currency ? group(whole) : whole;
	const decimals = look.currency ? fraction : fraction.replace(/0+$/u, '');
	const text = `${look.currency ?? ''}${digits}${decimals ? `.${decimals}` : ''}`;
	if (value >= 0 || /^\D*0*\.?0*$/u.test(text)) return text;
	return look.parentheses || look.currency ? `(${text})` : `-${text}`;
}

type Mark = { readonly literal: string } | { readonly place: string };

function marksOf(section: string): Mark[] {
	const out: Mark[] = [];
	for (let i = 0; i < section.length; i++) {
		const c = section[i]!;
		if (c === "'") {
			const end = section.indexOf("'", i + 1);
			out.push({ literal: section.slice(i + 1, end < 0 ? undefined : end) });
			i = end < 0 ? section.length : end;
		} else if (c === '`') return skip('unsupported-picture');
		else out.push('0#x.,+-'.includes(c) ? { place: c } : { literal: c });
	}
	return out;
}

/** `\# picture`: `positive;negative;zero`, with blanks where a `#` has no digit. */
export function numberPicture(value: number, picture: string): string {
	const sections = picture.split(/;(?=(?:[^']*'[^']*')*[^']*$)/u);
	const chosen = value < 0 && sections[1] !== undefined ? 1 : value === 0 && sections[2] !== undefined ? 2 : 0;
	const marks = marksOf(sections[chosen]!);
	const isPlace = (m: Mark, chars: string) => 'place' in m && chars.includes(m.place);
	const found = marks.findIndex((m) => isPlace(m, '.'));
	const point = found < 0 ? marks.length : found;
	const places = marks.slice(point).filter((m) => isPlace(m, '0#x')).length;
	const { whole, fraction } = plain(value, places);
	const nothing = !/[1-9]/u.test(whole + fraction);
	const comma = marks.some((m) => isPlace(m, ','));
	const left = marks.slice(0, point).filter((m) => isPlace(m, '0#x'));
	let digits = whole === '0' ? '' : whole;
	// A leading x drops the digits that do not fit.
	if (left[0] && isPlace(left[0], 'x')) digits = digits.slice(-left.length);
	const sign = chosen !== 0 || nothing || value > 0 ? '' : '-';
	const signed = marks.some((m) => isPlace(m, '+-'));
	let out = '', open = left.length, started = false;
	const digit = (fromRight: number) => {
		const c = digits[digits.length - 1 - fromRight];
		return c === undefined ? undefined : c + (comma && fromRight > 0 && fromRight % 3 === 0 ? ',' : '');
	};
	marks.slice(0, point).forEach((m) => {
		if ('literal' in m) out += m.literal;
		else if (m.place === '+') out += value < 0 ? '-' : value > 0 ? '+' : ' ';
		else if (m.place === '-') out += value < 0 ? '-' : ' ';
		else if (m.place !== ',') {
			if (!started) {
				started = true;
				if (!signed) out += sign;
				for (let i = digits.length - 1; i >= open; i--) out += digit(i);
			}
			open--;
			out += digit(open) ?? (m.place === '0' ? `0${comma && open > 0 && open % 3 === 0 ? ',' : ''}` : ' ');
		}
	});
	if (!started && !signed) out += sign + (left.length ? '' : comma ? group(digits) : digits);
	let at = 0;
	marks.slice(point).forEach((m) => {
		if ('literal' in m) out += m.literal;
		else if (m.place === '.') out += '.';
		else if ('0#x'.includes(m.place)) {
			const rest = fraction.slice(at);
			out += m.place === '#' && !/[1-9]/u.test(rest) ? ' ' : fraction[at] ?? '0';
			at++;
		} else if (m.place === '+' || m.place === '-') out += value < 0 ? '-' : m.place === '+' ? '+' : ' ';
	});
	return out;
}

/** `\@ picture`. Names of months and days are in the language of `locale`. */
export function datePicture(date: Date, picture: string, locale: string): string {
	const name = (options: Intl.DateTimeFormatOptions) => new Intl.DateTimeFormat(locale, options).format(date);
	const two = (n: number) => String(n).padStart(2, '0');
	const hour = date.getHours() % 12 || 12;
	let out = '';
	for (let i = 0; i < picture.length;) {
		const rest = picture.slice(i);
		const c = rest[0]!;
		if (c === "'") {
			const end = rest.indexOf("'", 1);
			out += rest.slice(1, end < 0 ? undefined : end);
			i += end < 0 ? rest.length : end + 1;
			continue;
		}
		const half = /^am\/pm/iu.exec(rest);
		if (half) {
			out += date.getHours() < 12 ? 'AM' : 'PM';
			i += half[0].length;
			continue;
		}
		const run = /^(d{1,4}|M{1,4}|y{1,4}|h{1,2}|m{1,2}|s{1,2})/iu.exec(rest)?.[0];
		if (!run || [...run].some((x) => x !== c)) {
			if (/[abegw]/iu.test(c)) skip('unsupported-picture');
			out += c;
			i++;
			continue;
		}
		i += run.length;
		const long = run.length > 1;
		switch (c) {
			case 'd': case 'D': out += run.length > 2 ? name({ weekday: run.length === 4 ? 'long' : 'short' }) : long ? two(date.getDate()) : date.getDate(); break;
			case 'M': out += run.length > 2 ? name({ month: run.length === 4 ? 'long' : 'short' }) : long ? two(date.getMonth() + 1) : date.getMonth() + 1; break;
			case 'y': case 'Y':
				if (run.length % 2) skip('unsupported-picture');
				out += run.length === 2 ? two(date.getFullYear() % 100) : String(date.getFullYear()).padStart(4, '0');
				break;
			case 'h': out += long ? two(hour) : hour; break;
			case 'H': out += long ? two(date.getHours()) : date.getHours(); break;
			case 'm': out += long ? two(date.getMinutes()) : date.getMinutes(); break;
			case 's': case 'S': out += long ? two(date.getSeconds()) : date.getSeconds(); break;
			default: skip('unsupported-picture');
		}
	}
	return out;
}

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen',
	'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
const ORDINALS: Readonly<Record<string, string>> = { one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' };

function cardinal(n: number): string {
	if (n < 20) return ONES[n]!;
	if (n < 100) return `${TENS[Math.floor(n / 10)]}${n % 10 ? `-${ONES[n % 10]}` : ''}`;
	const [unit, word] = n < 1000 ? [100, 'hundred'] : [1000, 'thousand'];
	return `${cardinal(Math.floor(n / unit!))} ${word}${n % unit! ? ` ${cardinal(n % unit!)}` : ''}`;
}

const ordinalText = (n: number) => cardinal(n).replace(/[a-z]+$/u, (w) => ORDINALS[w] ?? (w.endsWith('y') ? `${w.slice(0, -1)}ieth` : `${w}th`));
const ordinal = (n: number) => `${n}${n % 100 > 10 && n % 100 < 14 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th'}`;

function roman(n: number): string {
	let out = '', left = n;
	for (const [value, text] of [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']] as const) {
		while (left >= value) { out += text; left -= value; }
	}
	return out;
}

const letters = (n: number) => String.fromCharCode(65 + ((n - 1) % 26)).repeat(Math.ceil(n / 26));

/** A list number in one of the formats of [MS-OSHARED] 2.2.1.3 MSONFC, or undefined for the others. */
export function levelNumber(n: number, format: number): string | undefined {
	// Word shows a space for a zero that the format cannot write.
	if (n < 0) return '';
	if (n === 0 && format >= 1 && format <= 4) return ' ';
	switch (format) {
		case 0: return String(n);
		case 1: return roman(n);
		case 2: return roman(n).toLowerCase();
		case 3: return letters(n);
		case 4: return letters(n).toLowerCase();
		case 5: return ordinal(n);
		case 6: case 7: {
			const words = format === 6 ? cardinal(n) : ordinalText(n);
			return words[0]!.toUpperCase() + words.slice(1);
		}
		case 22: return String(n).padStart(2, '0');
		default: return undefined;
	}
}

/** A number form, or undefined when `name` is not one. */
function numberForm(value: number, name: string): string | undefined {
	const n = roundTo(value, 0);
	const within = (max: number, min = 0) => (n < min || n > max ? skip('number-out-of-range') : n);
	switch (name.toLowerCase()) {
		case 'arabic': return String(n);
		case 'arabicdash': return `- ${n} -`;
		case 'ordinal': return value < 1 ? skip('number-out-of-range') : ordinal(within(0x7fffffff));
		case 'cardtext': return cardinal(within(999_999));
		case 'ordtext': return ordinalText(within(999_999));
		case 'dollartext': {
			const whole = Math.floor(value);
			if (whole < 0 || whole > 999_999) skip('number-out-of-range');
			return `${cardinal(whole)} and ${String(roundTo((value - whole) * 100, 0) % 100).padStart(2, '0')}/100`;
		}
		case 'hex': return within(0x7fffffff).toString(16).toUpperCase();
		case 'roman': { const r = roman(within(32_767, 1)); return name[0] === 'r' ? r.toLowerCase() : r; }
		case 'alphabetic': { const a = letters(within(780, 1)); return name[0] === 'a' ? a.toLowerCase() : a; }
		default: return undefined;
	}
}

/** `\* name`, applied one after the other. `value` is the number behind `text`, when there is one. */
export function generalFormat(text: string, value: number | undefined, names: readonly string[]): string {
	let out = text;
	for (const name of names) {
		switch (name.toLowerCase()) {
			case 'mergeformat': case 'charformat': continue;
			case 'upper': out = out.toUpperCase(); continue;
			case 'lower': out = out.toLowerCase(); continue;
			case 'firstcap': out = out.replace(/\p{L}/u, (c) => c.toUpperCase()); continue;
			case 'caps': out = out.toLowerCase().replaceAll(/(?<![\p{L}\p{N}'’])\p{L}/gu, (c) => c.toUpperCase()); continue;
			default: out = numberForm(value ?? skip('unsupported-format'), name) ?? skip('unsupported-format');
		}
	}
	return out;
}
