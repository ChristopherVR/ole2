/**
 * Bounded parser from A1 formula text (en-US, no leading `=` required) to a
 * syntax tree. It accepts what `decodeFormula` produces and what a user would
 * type: operators with Excel's precedence (unary minus binds tighter than `^`),
 * ranges, unions and intersections, sheet-qualified references, names, array
 * constants, error values and function calls. Whitespace is kept in the tree.
 *
 * @module legacy-excel-formula-parse
 */
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';

export type XlsFormulaFailure =
	| 'invalid-formula'
	| 'formula-too-long'
	| 'formula-too-deep'
	| 'formula-reference-out-of-range'
	| 'formula-external-reference'
	| 'formula-unknown-sheet'
	| 'formula-unknown-name'
	| 'formula-unknown-function'
	| 'formula-argument-count'
	| 'formula-not-supported-here';

export class XlsFormulaError extends Error {
	constructor(
		readonly reason: XlsFormulaFailure,
		detail?: string,
	) {
		super(detail ? `${reason}: ${detail}` : reason);
		this.name = 'XlsFormulaError';
	}
}

export interface CellPoint {
	row: number;
	col: number;
	rowRel: boolean;
	colRel: boolean;
}

/** `sheets` is undefined for a local reference; `deleted` marks a `#REF!` sheet. */
export interface SheetSpan {
	first: string;
	last: string;
	/** Path of another workbook. */
	book?: string;
	deleted?: boolean;
}

/** Rows of a list; `row` is the one of the formula. */
export type ListItem = 'all' | 'data' | 'headers' | 'totals' | 'row';

export type ArrayValue = number | string | boolean | { error: number };

export type FormulaNode = { ws: string } & (
	| { type: 'number'; value: number }
	| { type: 'string'; value: string }
	| { type: 'boolean'; value: boolean }
	| { type: 'error'; code: number }
	| { type: 'missing' }
	| { type: 'array'; rows: ArrayValue[][] }
	| { type: 'ref'; first: CellPoint; last?: CellPoint; sheets?: SheetSpan }
	| { type: 'refError'; sheets?: SheetSpan }
	/** `book` is the path of another workbook; without it, `sheet` can also be the file name of one. */
	| { type: 'name'; name: string; sheet?: string; book?: string }
	/** `Table1[[#Totals],[Price]]`. Without `list` it is the one around the formula; without `from` it is every column. */
	| { type: 'list'; list?: string; items: ListItem[]; from?: string; to?: string }
	| { type: 'call'; name: string; args: FormulaNode[]; closeWs: string }
	| { type: 'group'; inner: FormulaNode; closeWs: string }
	| { type: 'unary'; op: '+' | '-' | '%'; arg: FormulaNode }
	| { type: 'binary'; op: string; left: FormulaNode; right: FormulaNode }
);

const MAX_TEXT = 8192;
/** Recursion bound; one parenthesis or call uses two levels. */
const MAX_DEPTH = 160;
const ERRORS = new Map(Object.entries(BIFF_ERRORS).map(([code, text]) => [text, Number(code)]));
const LIST_ITEMS: Readonly<Record<string, ListItem>> = {
	'#all': 'all',
	'#data': 'data',
	'#headers': 'headers',
	'#totals': 'totals',
	'#this row': 'row',
};
/** `[Book.xls]Sheet!`, unlike the brackets of a list. */
const OTHER_BOOK = /^\[[^[\]]+\][^ \t-\r\u00a0'!()[\]{}"#,;+\-*/^&=<>%]+!/;
const NAME_START = /[\p{L}_\\]/u;
const NAME_PART = /[\p{L}\p{N}\p{M}_.\\?]/u;
const PRECEDENCE: Readonly<Record<string, number>> = {
	'=': 1,
	'<>': 1,
	'<': 1,
	'>': 1,
	'<=': 1,
	'>=': 1,
	'&': 2,
	'+': 3,
	'-': 3,
	'*': 4,
	'/': 4,
	'^': 5,
};

export function parseColumn(text: string): number {
	let value = 0;
	for (const char of text.toUpperCase()) value = value * 26 + char.charCodeAt(0) - 64;
	return value - 1;
}

export function parseFormula(source: string): FormulaNode {
	const text = source.startsWith('=') ? source.slice(1) : source;
	if (text.length > MAX_TEXT) throw new XlsFormulaError('formula-too-long');
	if (/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(text))
		throw new XlsFormulaError('invalid-formula', 'unpaired surrogate');
	const parser = new Parser(text);
	const node = parser.expression(0, false);
	parser.end();
	return node;
}

class Parser {
	#at = 0;
	#depth = 0;
	constructor(private readonly text: string) {}

	#fail(detail?: string): never {
		throw new XlsFormulaError('invalid-formula', detail ?? `at character ${this.#at + 1}`);
	}

	#ws(): string {
		const start = this.#at;
		while (/[ \r\n]/.test(this.text[this.#at] ?? '')) this.#at++;
		return this.text.slice(start, this.#at).replace(/\r\n?/g, '\n');
	}

	#take(token: string): boolean {
		if (!this.text.startsWith(token, this.#at)) return false;
		this.#at += token.length;
		return true;
	}

	end(): void {
		this.#ws();
		if (this.#at < this.text.length) this.#fail();
	}

	#nested<T>(run: () => T): T {
		if (++this.#depth > MAX_DEPTH) throw new XlsFormulaError('formula-too-deep');
		const value = run();
		this.#depth--;
		return value;
	}

	/** Binary operators by precedence climbing. `union` allows `,` as an operator. */
	expression(minimum: number, union: boolean): FormulaNode {
		return this.#nested(() => {
			let left = this.#unary(union);
			// A left-associative chain nests as deeply in the tree as it is long.
			for (;;) {
				const start = this.#at;
				const ws = this.#ws();
				const op = ['<>', '<=', '>=', '=', '<', '>', '&', '+', '-', '*', '/', '^'].find((item) =>
					this.text.startsWith(item, this.#at),
				);
				if (!op || PRECEDENCE[op]! <= minimum) {
					this.#at = start;
					return left;
				}
				this.#at += op.length;
				const right = this.expression(PRECEDENCE[op]!, union);
				left = { ws, type: 'binary', op, left, right };
			}
		});
	}

	/** Signs bind before `%`, so `-A1%` is `(-A1)%`. */
	#unary(union: boolean): FormulaNode {
		return this.#percent(this.#signed(union));
	}

	#signed(union: boolean): FormulaNode {
		return this.#nested(() => {
			const start = this.#at;
			const ws = this.#ws();
			const sign = this.text[this.#at];
			if (sign !== '-' && sign !== '+') {
				this.#at = start;
				return this.#reference(union);
			}
			this.#at++;
			if (sign === '-' && /[0-9.]/.test(this.text[this.#at] ?? '') && !this.#rowSpanAhead())
				return { ws, type: 'number', value: -this.#number() };
			return { ws, type: 'unary', op: sign, arg: this.#signed(union) };
		});
	}

	#rowSpanAhead(): boolean {
		return /^\d+:/.test(this.text.slice(this.#at, this.#at + 12));
	}

	#percent(node: FormulaNode): FormulaNode {
		let out = node;
		for (let count = 0; ; count++) {
			const start = this.#at;
			const ws = this.#ws();
			if (!this.#take('%')) {
				this.#at = start;
				return out;
			}
			if (count >= MAX_DEPTH) throw new XlsFormulaError('formula-too-deep');
			out = { ws, type: 'unary', op: '%', arg: out };
		}
	}

	/** Reference operators: `:` first, then space (intersection), then `,` (union). */
	#reference(union: boolean): FormulaNode {
		let left = this.#intersection();
		while (union) {
			const start = this.#at;
			const ws = this.#ws();
			if (!this.#take(',')) {
				this.#at = start;
				break;
			}
			const right = this.#intersection();
			if (!isReference(left) || !isReference(right)) this.#fail('union of values');
			left = { ws, type: 'binary', op: ',', left, right };
		}
		return left;
	}

	#intersection(): FormulaNode {
		let left = this.#range();
		for (;;) {
			const start = this.#at;
			const ws = this.#ws();
			const next = this.text[this.#at] ?? '';
			if (!ws || !(NAME_START.test(next) || /[$'(#0-9]/.test(next)) || !isReference(left)) {
				this.#at = start;
				return left;
			}
			const right = this.#range();
			if (!isReference(right)) this.#fail('intersection of values');
			// The first space is the operator; any other belongs to the layout.
			left = { ws: ws.slice(1), type: 'binary', op: ' ', left, right };
		}
	}

	#range(): FormulaNode {
		let left = this.#operand();
		for (;;) {
			const start = this.#at;
			const ws = this.#ws();
			if (!this.#take(':')) {
				this.#at = start;
				return left;
			}
			const right = this.#operand();
			if (!isReference(left) || !isReference(right)) this.#fail('range of values');
			left = { ws, type: 'binary', op: ':', left, right };
		}
	}

	#operand(): FormulaNode {
		const ws = this.#ws();
		const char = this.text[this.#at] ?? '';
		if (char === '(') {
			this.#at++;
			const inner = this.expression(0, true);
			const closeWs = this.#ws();
			if (!this.#take(')')) this.#fail();
			return { ws, type: 'group', inner, closeWs };
		}
		if (char === '"') return { ws, type: 'string', value: this.#string() };
		if (char === '{') return { ws, type: 'array', rows: this.#array() };
		const rows = this.#rowSpan();
		if (rows) return { ws, type: 'ref', ...rows };
		if (/[0-9.]/.test(char)) return { ws, type: 'number', value: this.#number() };
		if (char === '#') return { ws, ...this.#errorOrDeleted() };
		if (char === '[' && !OTHER_BOOK.test(this.text.slice(this.#at, this.#at + 300))) return { ws, type: 'list', ...this.#listPart() };
		const sheets = this.#sheets();
		if (sheets) {
			if (this.#take('#REF!')) return { ws, type: 'refError', sheets };
			const ref = this.#rowSpan() ?? this.#cells();
			if (ref) return this.#spill({ ws, type: 'ref', ...ref, sheets });
			const name = this.#identifier();
			if (name && sheets.first === sheets.last && sheets.book !== undefined)
				return { ws, type: 'name', name, sheet: sheets.first, book: sheets.book };
			if (!name || sheets.first !== sheets.last) this.#fail();
			return { ws, type: 'name', name, sheet: sheets.first };
		}
		const ref = this.#cells();
		if (ref) return this.#spill({ ws, type: 'ref', ...ref });
		const name = this.#identifier();
		if (!name) this.#fail();
		if (this.#take('(')) return { ws, type: 'call', name, ...this.#args() };
		if (this.text[this.#at] === '[') return { ws, type: 'list', list: name, ...this.#listPart() };
		if (/^(TRUE|FALSE)$/i.test(name))
			return { ws, type: 'boolean', value: name.toUpperCase() === 'TRUE' };
		return { ws, type: 'name', name };
	}

	/** The brackets after the name of a list: `[Price]`, `[#Totals]`, `[@Price]` or `[[#All],[Price]:[Sum]]`. */
	#listPart(): { items: ListItem[]; from?: string; to?: string } {
		this.#at++;
		this.#ws();
		if (this.#take(']')) return { items: [] };
		const items: ListItem[] = [];
		if (this.#take('@')) items.push('row');
		if (items.length && this.#take(']')) return { items };
		if (this.text[this.#at] !== '[') {
			const { text, item } = this.#listName();
			return item ? { items: [...items, item] } : { items, from: text };
		}
		let columns: { from?: string; to?: string } = {};
		for (;;) {
			this.#ws();
			if (!this.#take('[')) this.#fail();
			const { text, item } = this.#listName();
			if (item) items.push(item);
			else if (columns.from !== undefined) this.#fail();
			else {
				columns = { from: text };
				this.#ws();
				if (this.#take(':')) {
					this.#ws();
					if (!this.#take('[')) this.#fail();
					const last = this.#listName();
					if (last.item) this.#fail();
					columns.to = last.text;
				}
			}
			this.#ws();
			if (this.#take(']')) return { items, ...columns };
			if (!this.#take(',')) this.#fail();
		}
	}

	/** Text up to the closing bracket; `'` stands before a special character. */
	#listName(): { text: string; item?: ListItem } {
		const start = this.#at;
		let text = '';
		for (;;) {
			const char = this.text[this.#at++];
			if (char === undefined || char === '[') this.#fail();
			if (char === ']') break;
			text += char === "'" ? (this.text[this.#at++] ?? this.#fail()) : char;
		}
		if (this.text[start] !== '#') return { text: text.replace(/\r\n?/g, '\n') };
		const item = LIST_ITEMS[text.trim().toLowerCase()];
		return item ? { text, item } : this.#fail();
	}

	/** `A1#`, the whole array that starts in a cell. */
	#spill(ref: FormulaNode & { type: 'ref' }): FormulaNode {
		if (ref.last || !this.#take('#')) return ref;
		return { ws: ref.ws, type: 'call', name: 'ANCHORARRAY', args: [{ ...ref, ws: '' }], closeWs: '' };
	}

	#args(): { args: FormulaNode[]; closeWs: string } {
		const args: FormulaNode[] = [];
		const start = this.#at;
		let closeWs = this.#ws();
		if (this.#take(')')) return { args, closeWs };
		this.#at = start;
		for (;;) {
			const before = this.#at;
			const ws = this.#ws();
			if (this.text[this.#at] === ',' || this.text[this.#at] === ')')
				args.push({ ws, type: 'missing' });
			else {
				this.#at = before;
				args.push(this.expression(0, false));
			}
			closeWs = this.#ws();
			if (this.#take(')')) return { args, closeWs };
			if (!this.#take(',')) this.#fail();
			if (args.length > 255) throw new XlsFormulaError('formula-argument-count');
		}
	}

	#number(): number {
		const match = /^(\d+\.?\d*|\.\d+)(E[+-]?\d+)?/i.exec(this.text.slice(this.#at, this.#at + 400));
		if (!match) this.#fail();
		const value = Number(match[0]);
		if (!Number.isFinite(value)) this.#fail('number out of range');
		this.#at += match[0].length;
		return value;
	}

	#string(): string {
		let value = '';
		this.#at++;
		for (;;) {
			const end = this.text.indexOf('"', this.#at);
			if (end < 0) this.#fail('unterminated string');
			value += this.text.slice(this.#at, end);
			this.#at = end + 1;
			if (this.text[this.#at] !== '"') return value;
			value += '"';
			this.#at++;
		}
	}

	#errorCode(): number | undefined {
		for (const [text, code] of ERRORS) if (this.#take(text)) return code;
		return undefined;
	}

	#errorOrDeleted():
		| { type: 'error'; code: number }
		| { type: 'refError'; sheets?: SheetSpan }
		| { type: 'ref'; first: CellPoint; last?: CellPoint; sheets: SheetSpan } {
		const code = this.#errorCode();
		if (code === undefined) this.#fail();
		if (code !== ERRORS.get('#REF!')) return { type: 'error', code };
		const sheets: SheetSpan = { first: '#REF', last: '#REF', deleted: true };
		if (this.#take('#REF!')) return { type: 'refError', sheets };
		const ref = this.#rowSpan() ?? this.#cells();
		return ref ? { type: 'ref', ...ref, sheets } : { type: 'refError' };
	}

	#array(): ArrayValue[][] {
		this.#at++;
		const rows: ArrayValue[][] = [[]];
		for (;;) {
			this.#ws();
			rows.at(-1)!.push(this.#arrayValue());
			this.#ws();
			if (this.#take(',')) continue;
			if (this.#take(';')) {
				rows.push([]);
				continue;
			}
			if (!this.#take('}')) this.#fail();
			if (rows.some((row) => row.length !== rows[0]!.length)) this.#fail('uneven array');
			if (rows[0]!.length > 256) this.#fail('array too wide');
			return rows;
		}
	}

	#arrayValue(): ArrayValue {
		const char = this.text[this.#at] ?? '';
		if (char === '"') return this.#string();
		if (char === '#') {
			const error = this.#errorCode();
			if (error === undefined) this.#fail();
			return { error };
		}
		if (/^TRUE\b/i.test(this.text.slice(this.#at, this.#at + 5))) return ((this.#at += 4), true);
		if (/^FALSE\b/i.test(this.text.slice(this.#at, this.#at + 6))) return ((this.#at += 5), false);
		const negative = this.#take('-');
		if (!negative) this.#take('+');
		const value = this.#number();
		return negative ? -value : value;
	}

	#identifier(): string | undefined {
		let end = this.#at;
		const first = String.fromCodePoint(this.text.codePointAt(end) ?? 0);
		if (!NAME_START.test(first)) return undefined;
		for (;;) {
			const char = String.fromCodePoint(this.text.codePointAt(end) ?? 0);
			if (!NAME_PART.test(char)) break;
			end += char.length;
		}
		const name = this.text.slice(this.#at, end);
		this.#at = end;
		return name;
	}

	/** `Sheet!`, `First:Last!`, `'Quoted name'!` or `'First:Last'!`. */
	#sheets(): SheetSpan | undefined {
		const start = this.#at;
		if (this.#take("'")) {
			let name = '';
			for (;;) {
				const end = this.text.indexOf("'", this.#at);
				if (end < 0) this.#fail('unterminated sheet name');
				name += this.text.slice(this.#at, end);
				this.#at = end + 1;
				if (this.text[this.#at] !== "'") break;
				name += "'";
				this.#at++;
			}
			if (!this.#take('!')) this.#fail();
			if (name.includes('[')) return this.#external(name);
			if (/[\\/]/.test(name)) return { first: name, last: name };
			const [first = '', last = first, extra] = name.split(':');
			if (extra !== undefined) this.#fail();
			return { first, last };
		}
		if (this.text[this.#at] === '[') {
			const end = this.text.indexOf('!', this.#at);
			const name = this.text.slice(this.#at, end);
			if (end < 0 || /['" \t-\r\u00a0(){},;]/.test(name)) this.#fail();
			this.#at = end + 1;
			return this.#external(name);
		}
		const match = /^([^ \t-\r\u00a0'!:()[\]{}"#,;+\-*/^&=<>%]+)(?::([^ \t-\r\u00a0'!:()[\]{}"#,;+\-*/^&=<>%]+))?!/.exec(
			this.text.slice(this.#at, this.#at + 80),
		);
		if (!match) {
			this.#at = start;
			return undefined;
		}
		this.#at += match[0].length;
		return { first: match[1]!, last: match[2] ?? match[1]! };
	}

	/** `path[Book.xls]Sheet` or `path[Book.xls]First:Last`. */
	#external(text: string): SheetSpan {
		const match = /^([^[\]]*)\[([^[\]]+)\]([^[\]:]+)(?::([^[\]:]+))?$/.exec(text);
		if (!match) throw new XlsFormulaError('formula-external-reference');
		const [, folder, file, first, last = first] = match;
		return { first: first!, last: last!, book: folder! + file! };
	}

	#boundary(): boolean {
		const next = String.fromCodePoint(this.text.codePointAt(this.#at) ?? 0);
		return !NAME_PART.test(next) && next !== '(' && next !== '!';
	}

	/** `3:5` or `$3:$5`. */
	#rowSpan(): { first: CellPoint; last: CellPoint } | undefined {
		const match = /^(\$?)(\d{1,7}):(\$?)(\d{1,7})/.exec(this.text.slice(this.#at, this.#at + 24));
		if (!match) return undefined;
		const start = this.#at;
		this.#at += match[0].length;
		if (!this.#boundary()) {
			this.#at = start;
			return undefined;
		}
		const a = Number(match[2]) - 1;
		const b = Number(match[4]) - 1;
		if (a < 0 || b < 0 || a > 65535 || b > 65535)
			throw new XlsFormulaError('formula-reference-out-of-range');
		const point = (row: number, rowRel: boolean, col: number): CellPoint => ({
			row,
			col,
			rowRel,
			colRel: false,
		});
		const relative = [!match[1], !match[3]] as const;
		return a <= b
			? { first: point(a, relative[0], 0), last: point(b, relative[1], 255) }
			: { first: point(b, relative[1], 0), last: point(a, relative[0], 255) };
	}

	/** `A1`, `A1:B2` or `A:C`, only when the text is not a longer name. */
	#cells(): { first: CellPoint; last?: CellPoint } | undefined {
		const start = this.#at;
		const columns = /^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})/i.exec(
			this.text.slice(this.#at, this.#at + 16),
		);
		if (columns) {
			this.#at += columns[0].length;
			const a = parseColumn(columns[2]!);
			const b = parseColumn(columns[4]!);
			if (this.#boundary() && a <= 255 && b <= 255) {
				const first = { row: 0, col: a, rowRel: false, colRel: !columns[1] };
				const last = { row: 65535, col: b, rowRel: false, colRel: !columns[3] };
				if (a <= b) return { first, last };
				return { first: { ...last, row: 0 }, last: { ...first, row: 65535 } };
			}
			this.#at = start;
		}
		const first = this.#cell();
		if (!first) return undefined;
		const single = this.#at;
		if (!this.#take(':')) return { first };
		const last = this.#cell();
		if (!last) {
			this.#at = single;
			return { first };
		}
		return orderPoints(first, last);
	}

	#cell(): CellPoint | undefined {
		const match = /^(\$?)([A-Z]{1,3})(\$?)(\d{1,7})/i.exec(this.text.slice(this.#at, this.#at + 14));
		if (!match) return undefined;
		const start = this.#at;
		this.#at += match[0].length;
		const row = Number(match[4]) - 1;
		const col = parseColumn(match[2]!);
		if (!this.#boundary() || row < 0 || row > 65535 || col > 255) {
			// `ABC1` is a cell only in newer grids; here it can still be a name.
			this.#at = start;
			return undefined;
		}
		return { row, col, rowRel: !match[3], colRel: !match[1] };
	}
}

/** Top-left and bottom-right corners, each keeping its own relative flags. */
function orderPoints(a: CellPoint, b: CellPoint): { first: CellPoint; last: CellPoint } {
	const [top, bottom] = a.row <= b.row ? [a, b] : [b, a];
	const [left, right] = a.col <= b.col ? [a, b] : [b, a];
	return {
		first: { row: top.row, rowRel: top.rowRel, col: left.col, colRel: left.colRel },
		last: { row: bottom.row, rowRel: bottom.rowRel, col: right.col, colRel: right.colRel },
	};
}

const REFERENCE_CALLS = new Set(['ANCHORARRAY', 'IF', 'CHOOSE', 'INDEX', 'OFFSET', 'INDIRECT']);

/** Whether a node can stand on either side of a reference operator. */
export function isReference(node: FormulaNode): boolean {
	switch (node.type) {
		case 'ref':
		case 'refError':
		case 'name':
		case 'list':
			return true;
		case 'group':
			return isReference(node.inner);
		case 'binary':
			return node.op === ':' || node.op === ',' || node.op === ' ';
		case 'call':
			return REFERENCE_CALLS.has(node.name.toUpperCase());
		default:
			return false;
	}
}
