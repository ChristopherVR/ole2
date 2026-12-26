/**
 * Calculated fields of pivot tables: formulas over the sums of other fields
 * (MS-XLS 2.2.5.3.5). Their tokens name fields through a list beside the formula.
 *
 * @module legacy-excel-pivot-formula
 */
import { ENGLISH } from './legacy-excel-locale.js';
import { XlsCalculator, type CalcWorkbook } from './legacy-excel-calc-engine.js';
import { XLS_CALC_FUNCTIONS } from './legacy-excel-calc-functions.js';
import { parseCalcTokens, type CalcNode } from './legacy-excel-calc-tokens.js';
import { Matrix, XlsCalcError, XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { compileFormula, type FormulaScope } from './legacy-excel-formula-compile.js';
import { parseFormula, XlsFormulaError, type FormulaNode } from './legacy-excel-formula-parse.js';
import { ByteWriter, refuse } from './legacy-excel-stream-model.js';
import { decodeFormulaBounded } from './legacy-excel-workbook-ptg.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

export interface CalculatedField {
	rgce: Uint8Array;
	/** Fields that the tokens name, by their position in this list. */
	fields: number[];
}

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
const PLAIN = /^[\p{L}_][\p{L}\p{N}_]*$/u;
/** Names that would read as a cell are quoted as well. */
const CELL = /^[a-z]{1,3}\d+$|^r\d*c\d*$|^(true|false)$/i;
const VOLATILE = /^(RAND|RANDBETWEEN|NOW|TODAY|OFFSET|INDIRECT|CELL|INFO|GETPIVOTDATA)$/i;

export function readCalculated(data: Uint8Array, fields: number[]): CalculatedField {
	const r = new ByteReader(data);
	const size = r.u16();
	if (r.u16() !== fields.length || size > r.remaining) refuse('pivot-calculation-not-supported');
	return { rgce: new Uint8Array(data.subarray(r.pos, r.pos + size)), fields };
}

export const writeCalculated = ({ rgce, fields }: CalculatedField): Uint8Array =>
	new ByteWriter().u16(rgce.length).u16(fields.length).bytes(rgce).done();

/** Formula text with the names of the fields. */
export function calculatedText({ rgce, fields }: CalculatedField, names: readonly string[]): string | undefined {
	const none = (): undefined => undefined;
	const context = {
		sheetPrefix: none,
		name: none,
		externName: none,
		field: (index: number): string | undefined => {
			const name = names[fields[index] ?? -1];
			if (name === undefined) return undefined;
			return PLAIN.test(name) && !CELL.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
		},
	};
	return decodeFormulaBounded(rgce, new Uint8Array(), context, { row: 0, col: 0 }, { maxChars: 65536, work: 1e6 }).text;
}

/** What a formula can name. */
interface Names {
	names: readonly string[];
	/** Position that a name stands for, when there are several names for one. */
	index?: readonly number[];
	/** Names that would read as a number or logical value are taken only with quotes. */
	quoted?: ReadonlySet<number>;
	missing: string;
}

/** Replace the names of fields, which can hold spaces, by plain ones the formula parser takes. */
function plainNames(text: string, { names, quoted, missing, index }: Names): string {
	const byLength = names
		.map((name, i) => ({ name, i }))
		.filter(({ i }) => !quoted?.has(i))
		.sort((a, b) => b.name.length - a.name.length);
	const letter = /[\p{L}\p{N}_.\\?]/u;
	let out = '';
	for (let at = 0; at < text.length; ) {
		const char = text[at]!;
		if (char === '"' || char === "'") {
			let end = at + 1;
			while (end < text.length && (text[end] !== char || text[end + 1] === char)) end += text[end] === char ? 2 : 1;
			const inner = text.slice(at + 1, end);
			if (char === '"') out += text.slice(at, end + 1);
			else {
				const field = names.findIndex((name) => same(name, inner.replace(/''/g, "'")));
				if (field < 0) refuse(missing);
				out += `\\f_${index?.[field] ?? field}`;
			}
			at = end + 1;
			continue;
		}
		const starts = !at || !letter.test(text[at - 1]!);
		const found = starts
			? byLength.find(({ name }) => {
					const next = text[at + name.length] ?? '';
					return name && same(text.slice(at, at + name.length), name) && next !== '(' && !letter.test(next);
				})
			: undefined;
		if (found) {
			out += `\\f_${index?.[found.i] ?? found.i}`;
			at += found.name.length;
		} else {
			out += char;
			at++;
		}
	}
	return out;
}

function checkNode(node: FormulaNode): void {
	if (node.type === 'call') {
		if (VOLATILE.test(node.name)) refuse('pivot-formula-not-supported');
		node.args.forEach(checkNode);
	} else if (node.type === 'group') checkNode(node.inner);
	else if (node.type === 'unary') checkNode(node.arg);
	else if (node.type === 'binary') {
		if ([':', ',', ' '].includes(node.op)) refuse('pivot-formula-not-supported');
		checkNode(node.left);
		checkNode(node.right);
	} else if (['ref', 'refError', 'array'].includes(node.type)) refuse('pivot-formula-not-supported');
}

/** Compile a formula such as `=Price*Units`; `names` are all fields of the cache. */
export const compileCalculated = (text: string, names: readonly string[]): CalculatedField =>
	compileNames(text, { names, missing: 'pivot-field-not-found' });

/** Compile a formula over the items of a field, such as `=Tea+'Green tea'` or `=Item[Tea]*2`. */
export function compileCalculatedItem(text: string, field: string, items: readonly string[]): CalculatedField {
	const own = items.map((_, i) => i);
	const quoted = new Set(own.filter((i) => !/^[\p{L}_]/u.test(items[i]!) || /^(true|false)$/i.test(items[i]!)));
	const names = [...items, ...items.map((item) => `${field}[${item}]`)];
	return compileNames(text, { names, index: [...own, ...own], quoted, missing: 'pivot-item-not-found' });
}

function compileNames(text: string, names: Names): CalculatedField {
	if (typeof text !== 'string' || !text.trim() || text.length > 8192) refuse('invalid-pivot-formula');
	const fields: number[] = [];
	const unsupported = (): never => refuse('pivot-formula-not-supported');
	const scope: FormulaScope = {
		sheets: () => undefined,
		macro: () => undefined,
		future: unsupported,
		addin: unsupported,
		name: (name) => {
			const field = /^\\f_(\d+)$/.exec(name)?.[1];
			if (field === undefined) return refuse(names.missing);
			let index = fields.indexOf(Number(field));
			if (index < 0) index = fields.push(Number(field)) - 1;
			return { index, pivotField: true };
		},
	};
	try {
		const plain = plainNames(text, names);
		checkNode(parseFormula(plain));
		return { rgce: compileFormula(plain, scope, { kind: 'cell' }).rgce, fields };
	} catch (error) {
		if (error instanceof XlsFormulaError) refuse('invalid-pivot-formula');
		throw error;
	}
}

/** Evaluates one calculated field for the sums of the fields it names. */
export class PivotFormula {
	readonly #tree: CalcNode;
	readonly #calculator: XlsCalculator;
	#values: readonly Scalar[] = [];

	constructor(
		readonly source: CalculatedField,
		date1904: boolean,
	) {
		const unsupported = (): never => {
			throw new XlsUncalculated('pivot-formula-not-supported');
		};
		const book: CalcWorkbook = {
			sheets: [],
			units: [],
			xti: () => undefined,
			reference: () => undefined,
			now: unsupported,
			random: unsupported,
			rules: { date1904, dateOrder: undefined, currency: '$', locale: ENGLISH, year: unsupported },
			names: source.fields.map((field, i) => ({
				name: String(field),
				tree: () => ({ type: 'value', value: this.#values[i] ?? 0 }),
			})),
		};
		this.#calculator = new XlsCalculator(book, XLS_CALC_FUNCTIONS);
		this.#tree = this.#checked(() => parseCalcTokens(source.rgce, new Uint8Array(), false, () => undefined));
	}

	#checked<T>(run: () => T): T {
		try {
			return run();
		} catch (error) {
			if (error instanceof XlsUncalculated) return refuse('pivot-formula-not-supported');
			throw error;
		}
	}

	evaluate(values: readonly Scalar[]): Scalar {
		this.#values = values;
		return this.#checked(() => {
			try {
				const place = { tab: 0, row: 0, col: 0, array: false, many: false, depth: 0 };
				const result = this.#calculator.evaluate(this.#tree, place, true);
				if (result instanceof Matrix) return result.at(0, 0);
				return typeof result === 'object' && result !== null && !(result instanceof XlsCalcError)
					? new XlsCalcError('#VALUE!')
					: result;
			} catch (error) {
				if (error instanceof XlsCalcError) return error;
				throw error;
			}
		});
	}
}
