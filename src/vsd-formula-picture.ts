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
