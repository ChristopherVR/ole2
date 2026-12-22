/**
 * Formulas of `=` fields ([ECMA-376] part 1, 17.16.3): arithmetic, comparisons,
 * functions, bookmarks and table cells. Word's own reading of numbers in text
 * is followed: `3 4` is 7, `(5)` is minus five and `2 apples` is 2.
 *
 * @module doc-field-formula
 */
import { FieldValueError, roundTo, skip } from './doc-field-format.js';
import type { NumberLook } from './doc-field-format.js';

export interface FormulaScope {
	/** Text of a bookmark; undefined when there is none. */
	bookmark(name: string): string | undefined;
	/** Texts of the cells that `A1`, `A1:B2`, `B:B` or `2:2` name; undefined outside a table. */
	cells(reference: string): readonly string[] | undefined;
	/** Texts of the cells on one side of the field, nearest first. */
	side(where: 'above' | 'below' | 'left' | 'right'): readonly string[] | undefined;
}

type Token = { readonly kind: 'number' | 'name' | 'op'; readonly text: string };

const NUMBER = /^(?:\d{1,3}(?:,\d{3})+(?!\d)|\d+)?(?:\.\d+)?/u;
const CURRENCY = /^[$€£¥]/u;
const CELLS = /^(?:[a-z]{1,2}\d{1,5}(?::[a-z]{1,2}\d{1,5})?|[a-z]{1,2}:[a-z]{1,2}|\d{1,5}:\d{1,5})(?![\p{L}\p{N}_])/iu;
const MAX_TOKENS = 4096, MAX_DEPTH = 64;

class Look implements NumberLook {
	places = 0;
	comma = false;
	currency: string | undefined;
	parentheses = false;
}

function tokenize(text: string, look: Look, lenient: boolean): Token[] {
	const out: Token[] = [];
	for (let i = 0; i < text.length;) {
		const rest = text.slice(i, i + 64);
		if (out.length > MAX_TOKENS) return skip('formula-error');
		if (/^\s/u.test(rest)) { i++; continue; }
		const cells = lenient ? undefined : CELLS.exec(rest)?.[0];
		if (cells) { out.push({ kind: 'name', text: cells }); i += cells.length; continue; }
		const number = NUMBER.exec(rest)?.[0];
		if (number) {
			look.places = Math.max(look.places, number.split('.')[1]?.length ?? 0);
			look.comma ||= number.includes(',');
			out.push({ kind: 'number', text: number.replaceAll(',', '') });
			i += number.length;
			continue;
		}
		const sign = CURRENCY.exec(rest)?.[0];
		if (sign) { look.currency ??= sign === '$' ? sign : look.currency; i += sign.length; continue; }
		const name = /^[\p{L}_][\p{L}\p{N}_]*/u.exec(rest)?.[0];
		if (name) { if (!lenient) out.push({ kind: 'name', text: name }); i += name.length; continue; }
		const op = /^(?:<=|>=|<>|[-+*/^%=<>(),])/u.exec(rest)?.[0];
		if (op) out.push({ kind: 'op', text: op });
		else if (!lenient) return skip('formula-error');
		i += op?.length ?? 1;
	}
	return out;
}

/** Number in a piece of text, the way Word reads a cell or bookmark; undefined when it holds none. */
export function textValue(text: string, look: Look = new Look()): number | undefined {
	if (!/\d/u.test(text)) return undefined;
	const own = new Look();
	const tokens: Token[] = [];
	for (const t of tokenize(text, own, true)) {
		if (t.kind === 'op' && t.text === ',') continue;
		// Numbers side by side add up.
		const before = tokens.at(-1);
		if ((t.kind === 'number' || t.text === '(') && before && (before.kind === 'number' || before.text === ')' || before.text === '%')) tokens.push({ kind: 'op', text: '+' });
		tokens.push(t);
	}
	try {
		const value = new Parser(tokens, own, undefined).all();
		look.places = Math.max(look.places, own.places);
		look.comma ||= own.comma;
		look.currency ??= own.currency;
		look.parentheses ||= own.parentheses;
		return value;
	} catch (error) {
		if (error instanceof FieldValueError) return undefined;
		throw error;
	}
}

/** A cell that a run of numbers goes on over: a bare number, amount or percentage. */
const isPlainNumber = (text: string) => /^\s*-?[$]?(?:\d[\d.,]*|\.\d+)%?\s*$/u.test(text);

class Parser {
	#at = 0;
	#depth = 0;

	constructor(readonly tokens: readonly Token[], readonly look: Look, readonly scope: FormulaScope | undefined) {}

	all(): number {
		const value = this.#comparison();
		if (this.#at < this.tokens.length) skip('formula-error');
		return value;
	}

	#is(...ops: string[]): string | undefined {
		const t = this.tokens[this.#at];
		return t?.kind === 'op' && ops.includes(t.text) ? t.text : undefined;
	}

	#take(...ops: string[]): string | undefined {
		const op = this.#is(...ops);
		if (op) this.#at++;
		return op;
	}

	#comparison(): number {
		if (++this.#depth > MAX_DEPTH) skip('formula-error');
		let value = this.#sum();
		for (let op = this.#take('=', '<>', '<', '>', '<=', '>='); op; op = this.#take('=', '<>', '<', '>', '<=', '>=')) {
			const other = this.#sum();
			value = Number(op === '=' ? value === other : op === '<>' ? value !== other : op === '<' ? value < other : op === '>' ? value > other : op === '<=' ? value <= other : value >= other);
		}
		this.#depth--;
		return value;
	}

	#sum(): number {
		let value = this.#product();
		for (let op = this.#take('+', '-'); op; op = this.#take('+', '-')) value = tidy(op === '+' ? value + this.#product() : value - this.#product());
		return value;
	}

	#product(): number {
		let value = this.#power();
		for (let op = this.#take('*', '/'); op; op = this.#take('*', '/')) {
			const other = this.#power();
			if (op === '/' && other === 0) skip('division-by-zero');
			if (op === '/') this.look.places = Math.max(this.look.places, 2);
			value = tidy(op === '*' ? value * other : value / other);
		}
		return value;
	}

	#power(): number {
		const value = this.#signed();
		if (!this.#take('^')) return value;
		if (++this.#depth > MAX_DEPTH) skip('formula-error');
		const result = value ** this.#power();
		this.#depth--;
		return Number.isFinite(result) ? result : skip('formula-error');
	}

	#signed(): number {
		let sign = 1;
		for (let op = this.#take('+', '-'); op; op = this.#take('+', '-')) if (op === '-') sign = -sign;
		let value = this.#operand();
		while (this.#take('%')) {
			value = tidy(value / 100);
			this.look.places = Math.max(this.look.places, 2);
		}
		return sign * value || 0;
	}

	#operand(): number {
		const t = this.tokens[this.#at++];
		if (!t) return skip('formula-error');
		if (t.kind === 'number') return Number(t.text);
		if (t.kind === 'op') {
			if (t.text !== '(') return skip('formula-error');
			const from = this.#at;
			const value = this.#comparison();
			if (!this.#take(')')) skip('formula-error');
			// A lone number in parentheses is an accountant's negative number.
			if (this.#at - from !== 2) return value;
			this.look.parentheses = true;
			return -value || 0;
		}
		if (this.#is('(')) return this.#call(t.text.toUpperCase());
		if (/^(?:true|false)$/iu.test(t.text)) return Number(t.text.toUpperCase() === 'TRUE');
		return this.#named(t.text);
	}

	#named(name: string): number {
		const text = this.scope?.bookmark(name);
		if (text !== undefined) return textValue(text, this.look) ?? 0;
		const cells = CELLS.test(name) ? this.scope?.cells(name) : undefined;
		if (!cells) return skip('undefined-bookmark');
		return cells.reduce((n, c) => n + (textValue(c, this.look) ?? 0), 0);
	}

	/** Values of one function argument; a range of cells gives several. */
	#argument(): number[] {
		const t = this.tokens[this.#at], after = this.tokens[this.#at + 1];
		if (t?.kind === 'name' && after?.kind === 'op' && (after.text === ',' || after.text === ')')) {
			const side = /^(?:above|below|left|right)$/iu.test(t.text) ? this.scope?.side(t.text.toLowerCase() as 'above') ?? skip('not-in-a-table') : undefined;
			if (side) {
				this.#at++;
				const values: number[] = [];
				for (const cell of side) {
					if (values.length && !isPlainNumber(cell)) break;
					const value = textValue(cell, this.look);
					if (value !== undefined) values.push(value);
				}
				return values;
			}
			const cells = CELLS.test(t.text) && this.scope?.bookmark(t.text) === undefined ? this.scope?.cells(t.text) : undefined;
			if (cells) {
				this.#at++;
				return cells.flatMap((c) => textValue(c, this.look) ?? []);
			}
		}
		return [this.#comparison()];
	}

	#call(name: string): number {
		this.#take('(');
		if (name === 'DEFINED') {
			const t = this.tokens[this.#at++];
			let known = t?.kind === 'number' || (t?.kind === 'name' && this.scope?.bookmark(t.text) !== undefined);
			if (!this.#take(')')) {
				this.#at--;
				try { this.#comparison(); known = true; } catch (error) { if (!(error instanceof FieldValueError)) throw error; return skip('formula-error'); }
				if (!this.#take(')')) skip('formula-error');
			}
			return Number(known);
		}
		const args: number[][] = [];
		if (!this.#take(')')) {
			do args.push(this.#argument()); while (this.#take(','));
			if (!this.#take(')')) skip('formula-error');
		}
		const all = args.flat();
		const one = (n: number) => (args.length === n && all.length === n ? all : skip('formula-error'));
		switch (name) {
			case 'SUM': return tidy(all.reduce((n, v) => tidy(n + v), 0));
			case 'PRODUCT': return tidy(all.reduce((n, v) => n * v, all.length ? 1 : 0));
			case 'AVERAGE': return all.length ? tidy(all.reduce((n, v) => n + v, 0) / all.length) : skip('division-by-zero');
			case 'COUNT': return all.length;
			case 'MAX': return all.length ? all.reduce((a, b) => Math.max(a, b)) : 0;
			case 'MIN': return all.length ? all.reduce((a, b) => Math.min(a, b)) : 0;
			case 'ABS': return Math.abs(one(1)[0]!);
			case 'INT': return Math.trunc(one(1)[0]!);
			case 'SIGN': return Math.sign(one(1)[0]!);
			case 'NOT': return Number(one(1)[0] === 0);
			case 'AND': return Number(one(2).every((v) => v !== 0));
			case 'OR': return Number(one(2).some((v) => v !== 0));
			case 'MOD': { const [a, b] = one(2); return b === 0 ? skip('division-by-zero') : tidy(a! % b!); }
			case 'ROUND': {
				const [a, places] = one(2);
				this.look.places = Math.max(this.look.places, Math.min(15, Math.max(0, Math.trunc(places!))));
				return roundTo(a!, Math.trunc(places!));
			}
			case 'IF': { const [test, yes, no] = one(3); return test !== 0 ? yes! : no!; }
			default: return skip('formula-error');
		}
	}
}

/** Drop binary noise such as 0.1 + 0.2, and refuse what is no number. */
const tidy = (value: number) => (Number.isFinite(value) ? Number(value.toPrecision(15)) : skip('formula-error'));

export function evaluateFormula(text: string, scope: FormulaScope): { value: number; look: NumberLook } {
	const look = new Look();
	const value = new Parser(tokenize(text, look, false), look, scope).all();
	return { value, look };
}
