/**
 * Criteria of `COUNTIF`, `SUMIFS` and the database functions, and wildcards.
 *
 * @module legacy-excel-calc-criteria
 */
import {
	compareText,
	errorOf,
	isError,
	parseNumber,
	round15,
	type Scalar,
	type TextRules,
} from './legacy-excel-calc-values.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';

const ERRORS = new Set<string>(Object.values(BIFF_ERRORS));

/** One wildcard pattern: `*`, `?` and `~` before a literal one. */
export class Pattern {
	readonly wild: boolean;
	readonly #parts: string[] = [];

	/** A tilde goes away and takes the next character as it is: in lookups and `SEARCH` `always`, elsewhere only in a text with a wildcard. */
	constructor(source: string, always = false) {
		let literal = '';
		if (!(always ? /[*?~]/ : /[*?]/).test(source)) {
			this.wild = false;
			if (source) this.#parts.push(`=${source.toLowerCase()}`);
			return;
		}
		let wild = false;
		for (let i = 0; i < source.length; i++) {
			const char = source[i]!;
			if (char === '~') literal += source[++i] ?? '';
			else if (char === '*' || char === '?') {
				wild = true;
				if (literal) this.#parts.push(`=${literal.toLowerCase()}`);
				literal = '';
				if (char === '?' || this.#parts.at(-1) !== '*') this.#parts.push(char);
			} else literal += char;
		}
		if (literal) this.#parts.push(`=${literal.toLowerCase()}`);
		this.wild = wild;
	}

	/** End of a match starting at `from`, or -1. Backtracks only to the last star. */
	#match(text: string, from: number, open: boolean): number {
		let at = from;
		let part = 0;
		let star = -1;
		let retry = 0;
		for (;;) {
			const item = this.#parts[part];
			if (item === undefined) {
				if (open || at === text.length) return at;
			} else if (item === '*') {
				star = part++;
				retry = at;
				continue;
			} else if (item === '?') {
				if (at < text.length) {
					at++;
					part++;
					continue;
				}
			} else if (text.startsWith(item.slice(1), at)) {
				at += item.length - 1;
				part++;
				continue;
			}
			if (star < 0 || retry >= text.length) return -1;
			at = ++retry;
			part = star + 1;
		}
	}

	/** Whether the whole text matches, ignoring case. */
	matches(text: string): boolean {
		return this.#match(text.toLowerCase(), 0, false) >= 0;
	}

	/** First position at or after `from` where the pattern matches, or -1. */
	search(text: string, from: number): number {
		const lower = text.toLowerCase();
		for (let at = from; at <= lower.length; at++) if (this.#match(lower, at, true) >= 0) return at;
		return -1;
	}
}

/** Test for a cell value. `null` stands for a blank cell. */
export function criterion(test: Scalar, rules: TextRules): (value: Scalar) => boolean {
	if (test === null) return (value) => value === 0;
	if (typeof test === 'number') return equalTo(test, rules);
	if (typeof test === 'boolean') return (value) => value === test;
	if (isError(test)) return (value) => value === test;
	const [, op = '', rest = ''] = /^(<>|<=|>=|=|<|>)?([^]*)$/.exec(test)!;
	const goal = literal(rest, rules);
	if (op === '' || op === '=') {
		if (rest === '') return op === '=' ? (value) => value === null : (value) => value === null || value === '';
		return equal(goal, rules);
	}
	if (op === '<>') {
		if (rest === '') return (value) => value !== null;
		if (typeof goal === 'number') {
			const rounded = round15(goal);
			return (value) => typeof value !== 'number' || round15(value) !== rounded;
		}
		const same = equal(goal, rules);
		return (value) => !same(value);
	}
	const holds = (order: number): boolean =>
		op === '<' ? order < 0 : op === '>' ? order > 0 : op === '<=' ? order <= 0 : order >= 0;
	return (value) => {
		if (typeof goal === 'number')
			return typeof value === 'number' && holds(Math.sign(round15(value) - round15(goal)));
		if (typeof goal === 'boolean') return typeof value === 'boolean' && holds(Number(value) - Number(goal));
		if (typeof goal === 'string') return typeof value === 'string' && holds(compareText(value, goal));
		return false;
	};
}

function literal(text: string, rules: TextRules): Scalar {
	const upper = text.toUpperCase();
	if (upper === 'TRUE') return true;
	if (upper === 'FALSE') return false;
	if (ERRORS.has(upper)) return errorOf(upper as (typeof BIFF_ERRORS)[number]);
	return parseNumber(text, rules) ?? text;
}

function equal(goal: Scalar, rules: TextRules): (value: Scalar) => boolean {
	if (typeof goal === 'number') return equalTo(goal, rules);
	if (typeof goal !== 'string') return (value) => value === goal;
	const pattern = new Pattern(goal);
	return (value) => typeof value === 'string' && pattern.matches(value);
}

/** A number, also written as text. */
function equalTo(goal: number, rules: TextRules): (value: Scalar) => boolean {
	const rounded = round15(goal);
	return (value) => {
		if (typeof value === 'number') return round15(value) === rounded;
		if (typeof value !== 'string') return false;
		const parsed = /\d/.test(value) ? parseNumber(value, rules) : undefined;
		return parsed !== undefined && round15(parsed) === rounded;
	};
}
