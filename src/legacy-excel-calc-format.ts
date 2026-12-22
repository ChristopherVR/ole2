/**
 * Number formats as `TEXT` applies them, with English names and separators.
 * Formats that need another locale are reported as not calculated.
 *
 * @module legacy-excel-calc-format
 */
import { lastSerial, serialToDate } from './legacy-excel-calc-dates.js';
import { E, generalText, round15, roundTo, XlsUncalculated } from './legacy-excel-calc-values.js';

type Token =
	| { type: 'digit'; char: '0' | '#' | '?' }
	/** `colon` marks one outside quotes, which only times may hold. */
	| { type: 'text'; text: string; colon?: boolean }
	| { type: 'point' | 'comma' | 'percent' | 'slash' | 'at' | 'general' }
	| { type: 'exponent'; plus: boolean }
	| { type: 'date'; unit: string; elapsed: boolean };

interface Section {
	tokens: Token[];
	condition?: { op: string; value: number };
	kind: 'number' | 'date' | 'text' | 'general';
}

const MONTHS = 'January February March April May June July August September October November December'.split(' ');
const DAYS = 'Sunday Monday Tuesday Wednesday Thursday Friday Saturday'.split(' ');
const cache = new Map<string, Section[]>();

const unsupported = (): never => {
	throw new XlsUncalculated('number-format');
};

function parse(format: string): Section[] {
	const known = cache.get(format);
	if (known) return known;
	const sections: Section[] = [];
	let tokens: Token[] = [];
	let condition: Section['condition'];
	const text = (value: string): void => {
		const last = tokens.at(-1);
		if (last?.type === 'text' && !last.colon) last.text += value;
		else tokens.push({ type: 'text', text: value });
	};
	const close = (): void => {
		const has = (type: Token['type']): boolean => tokens.some((token) => token.type === type);
		const kind = has('date') ? 'date' : has('at') ? 'text' : has('general') ? 'general' : 'number';
		if (kind === 'date' && (has('percent') || has('exponent') || has('at'))) unsupported();
		const points = tokens.filter((token) => token.type === 'point').length;
		if (kind === 'number' && points > 1) {
			let seen = 0;
			tokens = tokens.map((token) => (token.type === 'point' && seen++ > 0 ? { type: 'text', text: '.' } : token));
		}
		if (tokens.filter((token) => token.type === 'exponent').length > 1) throw E.VALUE;
		if (kind === 'number' && has('digit') && tokens.some((token) => token.type === 'text' && token.colon)) throw E.VALUE;
		if (tokens.filter((token) => token.type === 'date' && token.elapsed).length > 1) throw E.VALUE;
		if (kind === 'general' && has('digit')) throw E.VALUE;
		sections.push({ tokens, kind, ...(condition ? { condition } : {}) });
		tokens = [];
		condition = undefined;
	};
	let i = 0;
	while (i < format.length) {
		const char = format[i]!;
		const rest = format.slice(i);
		if (char === '"') {
			const end = format.indexOf('"', i + 1);
			if (end < 0) throw E.VALUE;
			text(format.slice(i + 1, end));
			i = end + 1;
			continue;
		}
		if (char === '\\') {
			if (i + 1 >= format.length) throw E.VALUE;
			text(format[i + 1]!);
			i += 2;
			continue;
		}
		if (char === '_') {
			if (i + 1 >= format.length) throw E.VALUE;
			text(' ');
			i += 2;
			continue;
		}
		// Filling has no width to fill in a text.
		if (char === '*') {
			if (i + 1 >= format.length) throw E.VALUE;
			i += 2;
			continue;
		}
		if (char === ';') {
			close();
			i++;
			if (sections.length > 3) throw E.VALUE;
			continue;
		}
		if (char === '[') {
			const end = format.indexOf(']', i);
			if (end < 0) throw E.VALUE;
			const inner = format.slice(i + 1, end);
			const test = /^(<=|>=|<>|<|>|=)\s*(-?[\d.]+(?:e[+-]?\d+)?)$/i.exec(inner);
			const symbol = /^\$([^-]*)(?:-([0-9a-f]+))?$/i.exec(inner);
			if (test) condition = { op: test[1]!, value: Number(test[2]) };
			else if (/^(h+|m+|s+)$/i.test(inner)) tokens.push({ type: 'date', unit: inner.toLowerCase(), elapsed: true });
			else if (symbol) {
				if (symbol[2] && !['409', '0409', '1009', '809', '0809', '2'].includes(symbol[2])) unsupported();
				if (symbol[1]) text(symbol[1]);
			} else if (!/^(black|blue|cyan|green|magenta|red|white|yellow|color ?\d{1,2})$/i.test(inner)) throw E.VALUE;
			i = end + 1;
			continue;
		}
		const word = /^(general|am\/pm|a\/p|y+|m+|d+|h+|s+)/i.exec(rest)?.[0];
		if (word) {
			if (/^g/i.test(word)) tokens.push({ type: 'general' });
			else tokens.push({ type: 'date', unit: /p/i.test(word) ? word : word.toLowerCase(), elapsed: false });
			i += word.length;
			continue;
		}
		const exponent = /^e([+-])/i.exec(rest);
		if (exponent) {
			tokens.push({ type: 'exponent', plus: exponent[1] === '+' });
			i += 2;
			continue;
		}
		if (char === '0' || char === '#' || char === '?') tokens.push({ type: 'digit', char });
		else if (char === '.') tokens.push({ type: 'point' });
		else if (char === ',') tokens.push({ type: 'comma' });
		else if (char === '%') tokens.push({ type: 'percent' });
		else if (char === '/') tokens.push({ type: 'slash' });
		else if (char === '@') tokens.push({ type: 'at' });
		else if (/[a-z[\]]/i.test(char)) return unsupported();
		else if (char === ':') tokens.push({ type: 'text', text: ':', colon: true });
		else text(char);
		i++;
	}
	close();
	if (cache.size > 500) cache.clear();
	cache.set(format, sections);
	return sections;
}

const holds = ({ op, value }: NonNullable<Section['condition']>, x: number): boolean =>
	op === '<' ? x < value : op === '>' ? x > value : op === '=' ? x === value : op === '<>' ? x !== value : op === '<=' ? x <= value : x >= value;

/** Decimal digits of a value, rounded to `places`, as Excel's 15 digits give them. */
function decimals(value: number, places: number): { whole: string; part: string } {
	const [mantissa = '0', exponentText = '0'] = value.toExponential(14).split('e');
	let digits = mantissa.replace('.', '');
	let point = Number(exponentText) + 1;
	const keep = point + places;
	if (keep < 0) return { whole: '', part: '0'.repeat(places) };
	if (keep < digits.length) {
		const up = digits[keep]! >= '5';
		const kept = digits.slice(0, keep);
		digits = up ? (BigInt(kept || '0') + 1n).toString().padStart(keep, '0') : kept;
		if (digits.length > keep) point++;
	}
	const whole = point > 0 ? digits.slice(0, point).padEnd(point, '0') : '';
	const part = (point < 0 ? '0'.repeat(-point) + digits : digits.slice(Math.max(point, 0))).padEnd(places, '0');
	return { whole: whole.replace(/^0+/, ''), part: part.slice(0, places) };
}

type DigitToken = Token & { type: 'digit' };
/** Digits set into placeholders from the right; the first one takes what is left over. */
function place(tokens: readonly Token[], digits: string, thousands: boolean): string {
	const slots = tokens.filter((token) => token.type === 'digit').length;
	let left = digits;
	let index = slots;
	let count = 0;
	const out: string[] = [];
	const put = (char: string): void => {
		if (thousands && count > 0 && count % 3 === 0) out.push(char === ' ' ? ' ' : ',');
		out.push(char);
		count++;
	};
	for (let i = tokens.length - 1; i >= 0; i--) {
		const token = tokens[i]!;
		if (token.type === 'text') out.push([...token.text].reverse().join(''));
		if (token.type !== 'digit') continue;
		index--;
		if (left) {
			put(left.at(-1)!);
			left = left.slice(0, -1);
			if (index === 0)
				while (left) {
					put(left.at(-1)!);
					left = left.slice(0, -1);
				}
		} else if (token.char === '0') put('0');
		else if (token.char === '?') put(' ');
	}
	return (slots ? '' : left) + [...out.join('')].reverse().join('');
}

/** Placeholders of a fraction and the closest fraction they can show. */
function split(tokens: readonly Token[], value: number) {
	const slash = tokens.findIndex((token) => token.type === 'slash');
	// Numerator: the run of placeholders before the slash.
	let start = slash;
	while (start > 0 && tokens[start - 1]!.type === 'digit') start--;
	let end = slash + 1;
	while (end < tokens.length && tokens[end]!.type === 'digit') end++;
	const above = tokens.slice(start, slash);
	const below = tokens.slice(slash + 1, end);
	const head = tokens.slice(0, start);
	const mixed = head.some((token) => token.type === 'digit');
	// A denominator such as 100 mixes literal digits and placeholders.
	let literal = '';
	for (const token of tokens.slice(slash + 1)) {
		if (token.type === 'digit' && token.char === '0' && literal) literal += '0';
		else if (token.type === 'text') {
			literal += /^[0-9]*/.exec(token.text)![0];
			if (/[^0-9]/.test(token.text)) break;
		} else break;
	}
	const fixed = /^[1-9]/.test(literal) ? literal : undefined;
	if (!above.length || (!below.length && !fixed)) return unsupported();
	const whole = mixed ? Math.floor(round15(value)) : 0;
	const rest = value - whole;
	let top: number;
	let bottom: number;
	if (fixed) {
		bottom = Number(fixed);
		top = Math.floor(round15(rest * bottom) + 0.5);
	} else [top, bottom] = approximate(rest, 10 ** Math.min(below.length, 7) - 1);
	return { slash, above, below, head, mixed, fixed, whole, top, bottom };
}

function fraction(tokens: readonly Token[], value: number): string {
	const parts = split(tokens, value);
	const { slash, above, below, head, mixed, fixed, whole, bottom } = parts;
	let { top } = parts;
	let shown = whole;
	if (mixed && top === bottom) [shown, top] = [whole + 1, 0];
	if (!mixed && fixed && top > 99999) throw E.VALUE;
	if (!mixed && value > 99999) return unsupported();
	const zero = mixed && top === 0 && !above.some((token) => (token as DigitToken).char === '0');
	const headText = place(head, mixed && (shown || top === 0) ? String(shown) : '', false);
	const tail = tokens
		.slice(slash + 1)
		.map((token) => (token.type === 'text' ? token.text : token.type === 'digit' && fixed ? token.char : ''))
		.join('')
		.slice(fixed?.length ?? 0);
	const denominator = fixed ?? left(below as DigitToken[], String(bottom));
	const middle = `${place(above, String(top), false)}/${denominator}`;
	if (zero) return `${headText}${' '.repeat(middle.length)}${tail}`;
	return `${headText}${middle}${tail}`;
}
/** Denominators are set from the left. */
function left(slots: readonly DigitToken[], digits: string): string {
	let out = digits;
	for (let i = digits.length; i < slots.length; i++) {
		if (slots[i]!.char === '0') out = `0${out}`;
		else if (slots[i]!.char === '?') out += ' ';
	}
	return out;
}
/** Last convergent of the continued fraction with a denominator up to a limit. */
function approximate(value: number, limit: number): [number, number] {
	let [a, b, c, d] = [0, 1, 1, 0];
	let x = value;
	for (let i = 0; i < 40; i++) {
		const term = Math.floor(x);
		const [top, bottom] = [term * c + a, term * d + b];
		if (bottom > limit) break;
		[a, b, c, d] = [c, d, top, bottom];
		const rest = x - term;
		if (rest < 1e-10) break;
		x = 1 / rest;
	}
	return [c, d];
}

function scientific(tokens: readonly Token[], value: number): string {
	const at = tokens.findIndex((token) => token.type === 'exponent');
	const { plus } = tokens[at] as Token & { type: 'exponent' };
	const before = tokens.slice(0, at);
	const point = before.findIndex((token) => token.type === 'point');
	const digitCount = (list: readonly Token[]): number => list.filter((token) => token.type === 'digit').length;
	const lead = Math.max(1, digitCount(point < 0 ? before : before.slice(0, point)));
	const places = point < 0 ? 0 : digitCount(before.slice(point));
	let exponent = value === 0 ? 0 : Math.floor(Math.log10(value) + 1e-13);
	if (value !== 0) exponent = Number(value.toExponential(14).split('e')[1]);
	const step = (power: number): number => Math.floor(power / lead) * lead;
	let power = lead === 1 ? exponent : step(exponent);
	const scaled = (): { whole: string; part: string } => decimals(Number(`${value.toExponential(14).split('e')[0]}e${exponent - power}`), places);
	let digits = scaled();
	if (value !== 0 && digits.whole.length > lead) {
		power = lead === 1 ? power + 1 : step(exponent + 1);
		digits = lead === 1 ? { whole: '1', part: digits.part } : scaled();
	}
	if (value === 0 && lead > 1) digits.whole = '0'.repeat(lead);
	const mantissa = compose(before, digits);
	const tail = tokens.slice(at + 1);
	return `${mantissa}E${power < 0 ? '-' : plus ? '+' : ''}${place(tail, String(Math.abs(power)), false)}`;
}

/** Integer and decimal digits set into a section's placeholders. */
function compose(tokens: readonly Token[], { whole, part }: { whole: string; part: string }, thousands = false): string {
	const point = tokens.findIndex((token) => token.type === 'point');
	const head = place(point < 0 ? tokens : tokens.slice(0, point), whole, thousands);
	if (point < 0) return head;
	let out = '';
	let at = 0;
	const last = part.search(/0*$/);
	for (const token of tokens.slice(point + 1)) {
		if (token.type === 'text') out += token.text;
		if (token.type !== 'digit') continue;
		const digit = part[at] ?? '0';
		if (at < last || token.char === '0') out += digit;
		else if (token.char === '?') out += ' ';
		at++;
	}
	return `${head}.${out}`;
}

function number(section: Section, value: number): string {
	let tokens = section.tokens.map((token): Token => (token.type === 'percent' ? { type: 'text', text: '%' } : token));
	const percent = section.tokens.filter((token) => token.type === 'percent').length;
	if (tokens.some((token) => token.type === 'slash')) {
		const digits = tokens.some((token) => token.type === 'digit');
		if (digits) return fraction(tokens, value * 100 ** percent);
		tokens = tokens.map((token) => (token.type === 'slash' ? { type: 'text', text: '/' } : token));
	}
	if (tokens.some((token) => token.type === 'exponent')) return scientific(tokens, value * 100 ** percent);
	const digitAt = tokens.flatMap((token, i) => (token.type === 'digit' ? [i] : []));
	if (!digitAt.length && !tokens.some((token) => token.type === 'point'))
		return tokens.map((token) => (token.type === 'text' ? token.text : token.type === 'comma' ? ',' : '')).join('');
	const point = tokens.findIndex((token) => token.type === 'point');
	const lastWhole = digitAt.filter((i) => point < 0 || i < point).at(-1) ?? -1;
	const firstDigit = digitAt[0] ?? 0;
	let thousands = false;
	let scale = 0;
	// Commas after the last placeholder, or right before the point, divide by a thousand.
	tokens.forEach((token, i) => {
		if (token.type !== 'comma') return;
		if (i > firstDigit && i < lastWhole) thousands = true;
		else if (i > lastWhole && (point < 0 || i < point || i > (digitAt.at(-1) ?? 0))) scale++;
	});
	tokens = tokens.filter((token) => token.type !== 'comma');
	const places = point < 0 ? 0 : digitAt.filter((i) => i > point).length;
	if (places > 127) throw E.VALUE;
	const shifted = Number(`${value.toExponential(14).split('e')[0]}e${Number(value.toExponential(14).split('e')[1]) + 2 * percent - 3 * scale}`);
	return compose(tokens, decimals(shifted, places), thousands);
}

function date(section: Section, value: number, date1904: boolean): string {
	const { tokens } = section;
	const spans = tokens.every((token) => token.type === 'text' || (token.type === 'date' && token.elapsed));
	if (value < 0 && (spans || date1904)) return `-${date(section, -value, date1904)}`;
	if (value < 0 || (!spans && value >= lastSerial(date1904) + 1)) throw E.VALUE;
	// Digits after a point that follows seconds are parts of a second.
	let places = 0;
	const parts: (Token | { type: 'sub'; digits: number })[] = [];
	for (let i = 0; i < tokens.length; i++) {
		const token = tokens[i]!;
		if (token.type === 'point' && tokens[i + 1]?.type === 'digit') {
			let digits = 0;
			while (tokens[i + 1]?.type === 'digit') {
				digits++;
				i++;
			}
			if (digits > 3) throw E.VALUE;
			places = Math.max(places, digits);
			parts.push({ type: 'sub', digits });
		} else if (token.type === 'digit') return unsupported();
		else parts.push(token);
	}
	const unit = 86400 * 10 ** places;
	const ticks = Math.floor(round15(value * unit) + 0.5);
	const day = Math.floor(ticks / unit);
	const inDay = ticks - day * unit;
	const seconds = Math.floor(inDay / 10 ** places);
	const sub = String(inDay % 10 ** places).padStart(places, '0');
	const calendar = serialToDate(day, date1904);
	if (!calendar && !spans) throw E.VALUE;
	const { year, month, day: dayOfMonth } = calendar ?? { year: 0, month: 1, day: 0 };
	const units = parts.flatMap((part, i) => (part.type === 'date' ? [i] : []));
	const half = units.some((i) => /p/i.test((parts[i] as { unit: string }).unit));
	const elapsed = Math.floor(ticks / 10 ** places);
	const pad = (n: number, width: number): string => String(n).padStart(width, '0');
	return parts
		.map((part, i) => {
			if (part.type === 'text') return part.text;
			if (part.type === 'slash') return '/';
			if (part.type === 'comma') return ',';
			if (part.type === 'point') return '.';
			if (part.type === 'sub') return `.${sub.slice(0, part.digits)}`;
			if (part.type !== 'date') return '';
			const { unit: name } = part;
			const width = name.length;
			if (part.elapsed)
				return pad(name[0] === 'h' ? Math.floor(elapsed / 3600) : name[0] === 'm' ? Math.floor(elapsed / 60) : elapsed, width);
			if (/p/i.test(name)) {
				const late = seconds >= 43200;
				if (width === 3) return late ? name[2]! : name[0]!;
				return late ? 'PM' : 'AM';
			}
			const hour = Math.floor(seconds / 3600);
			switch (name[0]) {
				case 'y':
					return width > 2 ? pad(year, 4) : pad(year % 100, 2);
				case 'd': {
					if (width < 3) return pad(dayOfMonth, width);
					const weekday = DAYS[(day + (date1904 ? 5 : 6)) % 7]!;
					return width === 3 ? weekday.slice(0, 3) : weekday;
				}
				case 'h':
					return pad(half ? hour % 12 || 12 : hour, Math.min(width, 2));
				case 's':
					return pad(seconds % 60, Math.min(width, 2));
				default: {
					const at = units.indexOf(i);
					const near = (step: number): string => (parts[units[at + step] ?? -1] as { unit?: string } | undefined)?.unit?.[0] ?? '';
					if (width < 3 && (near(-1) === 'h' || near(-1) === 's' || near(1) === 's')) return pad(Math.floor(seconds / 60) % 60, width);
					const text = MONTHS[month - 1]!;
					return width < 3 ? pad(month, width) : width === 3 ? text.slice(0, 3) : width === 5 ? text[0]! : text;
				}
			}
		})
		.join('');
}

/** `General` in the eleven characters that a cell and `TEXT` allow it. */
function shortGeneral(value: number): string {
	if (value === 0) return '0';
	if (value < 0) return `-${shortGeneral(-value)}`;
	const exponent = Number(value.toExponential(14).split('e')[1]);
	if (exponent < 11) {
		const places = Math.max(0, exponent < 0 ? 9 : 9 - exponent);
		const { whole, part } = decimals(value, places);
		const kept = part.replace(/0+$/, '');
		const full = generalText(value);
		if (whole.length > 11) return '1E+11';
		const lost = full.includes('E') || full.length > 11;
		if (exponent > -5 || !lost) return `${whole || '0'}${kept ? `.${kept}` : ''}`;
	}
	const [mantissa = '', power = ''] = value.toExponential(5).split('e');
	const size = Math.abs(Number(power));
	return `${mantissa.includes('.') ? mantissa.replace(/\.?0+$/, '') : mantissa}E${Number(power) < 0 ? '-' : '+'}${String(size).padStart(2, '0')}`;
}

function general(section: Section, value: number): string {
	return section.tokens
		.map((token) =>
			token.type === 'general' ? shortGeneral(value) : token.type === 'text' ? token.text : token.type === 'percent' ? '%' : '',
		)
		.join('');
}

/** A value in a number format. */
export function formatValue(value: number | string, format: string, date1904: boolean): string {
	const sections = parse(format);
	if (typeof value === 'string') {
		const section = sections.length > 3 ? sections[3]! : sections.find((item) => item.kind === 'text');
		if (!section) return value;
		return section.tokens.map((token) => (token.type === 'at' ? value : token.type === 'text' ? token.text : '')).join('');
	}
	const numeric = sections.length > 3 ? sections.slice(0, 3) : sections.filter((item) => item.kind !== 'text' || sections.length === 1);
	if (!numeric.length) return `${value < 0 ? '-' : ''}${shortGeneral(Math.abs(value))}`;
	let section: Section;
	let signed = false;
	if (numeric.some((item) => item.condition)) {
		const tested = numeric.map((item, i): boolean => {
			if (item.condition) return holds(item.condition, value);
			if (i === 0) return value > 0;
			if (i === 1 && numeric.length > 2) return value < 0;
			return true;
		});
		const at = tested.indexOf(true);
		if (at < 0) {
			if (numeric.length > 1) return unsupported();
			return shortGeneral(value);
		}
		section = numeric[at]!;
		signed = value < 0 && (at === 0 || !!numeric[0]!.condition);
		if (signed && section.condition && at > 0) signed = !/^</.test(section.condition.op);
	} else {
		const at = numeric.length === 1 || value > 0 ? 0 : value < 0 ? 1 : numeric.length > 2 ? 2 : 0;
		section = numeric[at]!;
		signed = value < 0 && at === 0;
	}
	if (section.kind === 'date') return date(section, value, date1904);
	const size = Math.abs(value);
	if (section.kind === 'text')
		return section.tokens.map((token) => (token.type === 'at' ? shortGeneral(value) : token.type === 'text' ? token.text : '')).join('');
	const text = section.kind === 'general' ? general(section, size) : number(section, size);
	if (!signed) return text;
	if (section.kind === 'number' && section.tokens.some((token) => token.type === 'slash')) {
		const slash = section.tokens.findIndex((token) => token.type === 'slash');
		const mixed = section.tokens.slice(0, slash).some((token, i, list) => token.type === 'digit' && list.slice(i).some((next) => next.type === 'text'));
		return mixed || !/^\D*0+\//.test(text) ? `-${text}` : text;
	}
	return section.kind === 'number' && !/[1-9]/.test(numberOnly(section, size)) ? text : `-${text}`;
}
/**
 * A value rounded to what its number format shows, for workbooks that calculate with
 * "precision as displayed". Excel picks the section by the sign and ignores conditions.
 */
export function displayedValue(value: number, format: string): number {
	const sections = parse(format).filter((item, i) => i < 3 && item.kind !== 'text');
	const section = sections[value < 0 && sections.length > 1 ? 1 : 0];
	if (!section || section.kind !== 'number' || value === 0) return value;
	const { tokens } = section;
	const digitAt = tokens.flatMap((token, i) => (token.type === 'digit' ? [i] : []));
	// An empty section rounds to a whole number; one with only text leaves the value alone.
	if (!digitAt.length && tokens.length) return value;
	const point = tokens.findIndex((token) => token.type === 'point');
	const percent = tokens.filter((token) => token.type === 'percent').length;
	const count = (from: number, to: number): number => digitAt.filter((i) => i > from && i < to).length;
	const slash = tokens.findIndex((token) => token.type === 'slash');
	if (slash >= 0) {
		const { whole, top, bottom } = split(tokens, Math.abs(value) * 100 ** percent);
		return (Math.sign(value) * (whole + top / bottom)) / 100 ** percent;
	}
	const exponent = tokens.findIndex((token) => token.type === 'exponent');
	if (exponent >= 0) return Number(value.toPrecision(15)) === 0 ? 0 : significant(value, 1 + (point < 0 ? 0 : count(point, exponent)));
	const lastDigit = digitAt.at(-1) ?? 0;
	const lastWhole = digitAt.filter((i) => point < 0 || i < point).at(-1) ?? -1;
	const scale = tokens.filter((token, i) => token.type === 'comma' && i > lastWhole && (point < 0 || i < point || i > lastDigit)).length;
	const places = (point < 0 ? 0 : count(point, tokens.length)) + 2 * percent - 3 * scale;
	return places > 15 ? value : roundTo(value, places);
}

function significant(value: number, digits: number): number {
	const exponent = Number(value.toExponential(14).split('e')[1]);
	return roundTo(value, digits - 1 - exponent);
}

/** Digits a section shows, without its literal text. */
function numberOnly(section: Section, value: number): string {
	if (!section.tokens.some((token) => token.type === 'digit')) return '1';
	return number({ ...section, tokens: section.tokens.map((token) => (token.type === 'text' ? { type: 'text', text: ' ' } : token)) }, value);
}
