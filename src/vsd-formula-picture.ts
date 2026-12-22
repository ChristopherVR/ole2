/** Number pictures of the ShapeSheet function `FORMAT`, such as `0.00 u` or `# #/8 u`. */
import { VSD_UNITS } from './vsd-formula-names.js';
import { UNIT_FEET_INCHES, UNIT_NUMBER, type VsdNumberValue } from './vsd-formula-value.js';

const UNIT_WORDS: Readonly<Record<string, string>> = { '%': '%' };

function unitText({ unit }: VsdNumberValue): string {
	if (unit === UNIT_NUMBER) return '';
	const { name } = VSD_UNITS.get(unit)!;
	return UNIT_WORDS[name] ?? `${name}.`;
}

/** Digits of a number for a mask of `0` and `#`, with `,` between thousands. */
function digits(value: number, mask: string): string | undefined {
	const [left = '', right = '', ...more] = mask.split('.');
	if (more.length || /,/.test(right)) return undefined;
	const places = right.length;
	const least = (left.match(/0/g) ?? []).length;
	const scale = 10 ** places;
	// Halves are rounded away from zero.
	const amount = Math.floor(value * scale + 0.5 + 1e-9) / scale;
	if (amount >= 1e15) return undefined;
	const [whole = '', part = ''] = amount.toFixed(places).split('.');
	let shown = whole === '0' ? '' : whole;
	shown = shown.padStart(least, '0');
	if (left.includes(',')) shown = shown.replace(/\B(?=(\d{3})+$)/g, ',');
	let kept = part;
	for (let i = places - 1; i >= 0 && right[i] === '#' && kept.endsWith('0'); i--) kept = kept.slice(0, -1);
	return kept ? `${shown}.${kept}` : shown;
}

function fraction(value: number, whole: string, top: string, bottom: string): string | undefined {
	const fixed = /^\d+$/.test(bottom) && Number(bottom) > 0 ? Number(bottom) : undefined;
	if (!fixed && !/^#+$/.test(bottom)) return undefined;
	const main = Math.floor(value);
	const rest = value - main;
	let best: readonly [number, number] = [0, 1];
	if (fixed) best = [Math.round(rest * fixed), fixed];
	else {
		let error = Infinity;
		for (let under = 1; under < 10 ** bottom.length; under++) {
			const over = Math.round(rest * under);
			const next = Math.abs(over / under - rest);
			if (next < error - 1e-12) [best, error] = [[over, under], next];
		}
	}
	let [over, under] = best;
	for (let by = under; by > 1; by--) {
		if (over % by || under % by) continue;
		over /= by;
		under /= by;
	}
	const total = main + (over === under ? 1 : 0);
	if (!over || over === under) return digits(total, whole) || '0';
	const lead = digits(total, whole);
	if (lead === undefined || !top) return undefined;
	return `${lead ? `${lead} ` : ''}${over}/${under}`;
}

/** Text of a number; undefined for a picture whose result is not known for certain. */
export function formatVsdPicture(value: VsdNumberValue, picture: string): string | undefined {
	if (value.unit === UNIT_FEET_INCHES || value.power !== 1) return undefined;
	const shown = value.value / VSD_UNITS.get(value.unit)!.size;
	const size = Math.abs(shown);
	if (/^@[+-]?$/.test(picture)) {
		// A number in a format for text has four decimal places.
		const text = (digits(size, '0.0000') ?? '') + unitSuffix(value);
		if (picture === '@+') return `${shown < 0 ? '-' : ''}${text.toUpperCase()}`;
		return `${shown < 0 ? '-' : ''}${text}`;
	}
	let output = '';
	let numbers = 0;
	let rest = picture;
	while (rest) {
		const quoted = /^"([^"]*)"/.exec(rest);
		const parts = /^([0#,]+) (#+)\/(#+|\d+)/.exec(rest);
		const power = /^(0(?:\.0+)?)E\+(0+)/.exec(rest);
		const mask = /^[0#][0#,]*(?:\.[0#]+)?/.exec(rest);
		let length = 1;
		if (quoted) {
			output += quoted[1];
			({ length } = quoted[0]);
		} else if (parts ?? power ?? mask) {
			if (numbers++) return undefined;
			let text: string | undefined;
			if (parts) text = fraction(size, parts[1]!, parts[2]!, parts[3]!);
			else if (power) {
				const places = (power[1]!.split('.')[1] ?? '').length;
				const [main = '', by = '0'] = size.toExponential(places).split('e');
				const exponent = `${Math.abs(Number(by))}`.padStart(power[2]!.length, '0');
				text = `${main}E${Number(by) < 0 ? '-' : '+'}${exponent}`;
			} else text = digits(size, mask![0]);
			if (text === undefined) return undefined;
			// The sign goes in front of everything that is written.
			output += (shown < 0 && /[1-9]/.test(text) ? '-' : '') + text;
			({ length } = (parts ?? power ?? mask)![0]);
		} else if (/^[uU]/.test(rest)) {
			const unit = unitText(value);
			output += rest[0] === 'U' ? unit.toUpperCase() : unit;
		} else if (/^[ $]/.test(rest)) output += rest[0];
		else return undefined;
		rest = rest.slice(length);
	}
	return numbers ? output : undefined;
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
	if (value.unit === UNIT_FEET_INCHES || power !== 1) return undefined;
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
	const unit = unitText(value);
	return unit && (unit === '%' ? unit : ` ${unit}`);
}
