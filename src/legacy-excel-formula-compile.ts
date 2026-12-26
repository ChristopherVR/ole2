/**
 * Compiles a formula syntax tree to BIFF8 tokens (`Rgce` and `RgbExtra`,
 * MS-XLS 2.5.198), the inverse of `decodeFormula`.
 *
 * Every operand and function token carries a class (reference, value or array)
 * that Excel derives from the position of the token. `Mode` is the class
 * inherited from the surrounding expression; argument types come from
 * `legacy-excel-function-signatures.ts`. `PtgAttr` jumps for `IF` and `CHOOSE`,
 * the `SUM` shortcut, whitespace and the volatile marker are written as Excel
 * writes them.
 *
 * @module legacy-excel-formula-compile
 */
import {
	isReference,
	parseFormula,
	XlsFormulaError,
	type CellPoint,
	type FormulaNode,
	type SheetSpan,
} from './legacy-excel-formula-parse.js';
import {
	argumentType,
	XLS_ADDIN_FUNCTIONS,
	XLS_FUNCTION_SIGNATURES,
	namedArgumentType,
	XLS_FUTURE_FUNCTIONS,
	type XlsArgumentType,
} from './legacy-excel-function-signatures.js';
import { ByteWriter, needsWide } from './legacy-excel-stream-model.js';

/** Workbook tables a formula can refer to. Missing entries are created by the implementation. */
export interface FormulaScope {
	/** `XTI` index of a sheet span, or undefined when a sheet does not exist. */
	sheets(span: SheetSpan): number | undefined;
	/**
	 * One-based `NAME` index, with an `XTI` index when the name belongs to another sheet;
	 * for `pivotField` a position in the list of fields beside the formula.
	 */
	name(name: string, sheet?: string, book?: string): { index: number; ixti?: number; pivotField?: boolean } | undefined;
	/** The cells a reference to a list stands for at the moment, for a formula in row `row`. */
	list?(node: FormulaNode & { type: 'list' }, row: number | undefined, col: number | undefined): FormulaNode & { type: 'ref' | 'refError' };
	/** One-based `NAME` index of an existing macro function. */
	macro(name: string): number | undefined;
	/** One-based `NAME` index of the hidden name of a newer function. */
	future(name: string): number;
	/** Add-in name position. */
	addin(name: string): { ixti: number; index: number };
}

export interface CompileOptions {
	/**
	 * `cell` and `array` formulas and defined names keep absolute coordinates.
	 * `condition` (conditional formats) and `list` (validation ranges) store
	 * relative coordinates as offsets from `row`/`col`, which other kinds need only for `Table1[@Price]`, and cannot name sheets other than `sheet`, their own.
	 */
	kind: 'cell' | 'array' | 'name' | 'condition' | 'list';
	row?: number;
	col?: number;
	sheet?: string;
}

export interface CompiledFormula {
	rgce: Uint8Array;
	extra: Uint8Array;
	volatile: boolean;
}

/** `Cell` formula, value in a reference argument of one, or array evaluation. */
type Mode = 'V' | 'W' | 'A';

const MAX_RGCE = 1800;
const REF_CLASS = 0x20;
const CLASS: Readonly<Record<Mode, number>> = { V: 0x40, W: 0x40, A: 0x60 };
const BINARY: Readonly<Record<string, number>> = {
	'+': 0x03,
	'-': 0x04,
	'*': 0x05,
	'/': 0x06,
	'^': 0x07,
	'&': 0x08,
	'<': 0x09,
	'<=': 0x0a,
	'=': 0x0b,
	'>=': 0x0c,
	'>': 0x0d,
	'<>': 0x0e,
	' ': 0x0f,
	',': 0x10,
	':': 0x11,
};
const VALUE_ONLY = new Set<XlsArgumentType>(['V', 'P', 'L', 'K', 'A']);

export function compileFormula(
	text: string,
	scope: FormulaScope,
	options: CompileOptions,
): CompiledFormula {
	return new Compiler(scope, options).run(parseFormula(text));
}

class Compiler {
	#out = new ByteWriter();
	readonly #extra = new ByteWriter();
	#volatile = false;
	readonly #array: boolean;
	readonly #relative: boolean;

	constructor(
		private readonly scope: FormulaScope,
		private readonly options: CompileOptions,
	) {
		this.#array = options.kind === 'array' || options.kind === 'name';
		this.#relative = options.kind === 'condition' || options.kind === 'list';
	}

	run(node: FormulaNode): CompiledFormula {
		const { kind } = this.options;
		if (kind === 'name') this.#node(node, 'A', true);
		else if (kind === 'list') this.#node(node, 'W', true);
		else this.#node(node, 'V', false);
		let rgce = this.#out.done();
		if (this.#volatile)
			rgce = new ByteWriter().u8(0x19).u8(0x01).u16(0).bytes(rgce).done();
		if (rgce.length > MAX_RGCE) throw new XlsFormulaError('formula-too-long');
		return { rgce, extra: this.#extra.done(), volatile: this.#volatile };
	}

	/** Run `write` into a separate buffer (jump distances need the size first). */
	#capture(write: () => void): Uint8Array {
		const outer = this.#out;
		this.#out = new ByteWriter();
		write();
		const bytes = this.#out.done();
		this.#out = outer;
		return bytes;
	}

	/** `PtgAttrSpace` for a whitespace run: `type` 0 before a token, 2 before `(`, 4 before `)`. */
	#space(ws: string, type: 0 | 2 | 4): void {
		for (const run of ws.match(/ {1,255}|\n{1,255}/g) ?? [])
			this.#out
				.u8(0x19)
				.u8(0x40)
				.u8(type + (run[0] === '\n' ? 1 : 0))
				.u8(run.length);
	}

	#class(mode: Mode, reference: boolean): number {
		return reference ? REF_CLASS : CLASS[mode];
	}

	#node(node: FormulaNode, mode: Mode, reference: boolean): void {
		const out = this.#out;
		switch (node.type) {
			case 'number':
				this.#space(node.ws, 0);
				if (Number.isInteger(node.value) && node.value >= 0 && node.value <= 65535 && !Object.is(node.value, -0))
					out.u8(0x1e).u16(node.value);
				else out.u8(0x1f).f64(node.value);
				return;
			case 'string': {
				if (node.value.length > 255) throw new XlsFormulaError('invalid-formula', 'string over 255 characters');
				this.#space(node.ws, 0);
				const wide = needsWide(node.value);
				out
					.u8(0x17)
					.u8(node.value.length)
					.u8(wide ? 1 : 0)
					.chars(node.value, wide);
				return;
			}
			case 'boolean':
				this.#space(node.ws, 0);
				out.u8(0x1d).u8(node.value ? 1 : 0);
				return;
			case 'error':
				this.#space(node.ws, 0);
				out.u8(0x1c).u8(node.code);
				return;
			case 'missing':
				this.#space(node.ws, 0);
				out.u8(0x16);
				return;
			case 'array':
				this.#arrayConstant(node, mode);
				return;
			case 'ref':
				this.#ref(node, this.#class(mode, reference));
				return;
			case 'refError':
				this.#space(node.ws, 0);
				if (node.sheets)
					out
						.u8(this.#class(mode, reference) | 0x1c)
						.u16(this.#sheets(node.sheets))
						.u32(0);
				else out.u8(this.#class(mode, reference) | 0x0a).u32(0);
				return;
			case 'list': {
				if (this.#relative || !this.scope.list) throw new XlsFormulaError('formula-not-supported-here', 'structured reference');
				this.#node(this.scope.list(node, this.options.row, this.options.col), mode, reference);
				return;
			}
			case 'name': {
				const name = this.scope.name(node.name, node.sheet, node.book);
				if (!name && !this.#relative && this.scope.list && node.sheet === undefined && node.book === undefined) {
					this.#node({ ws: node.ws, type: 'list', list: node.name, items: [] }, mode, reference);
					return;
				}
				if (!name) throw new XlsFormulaError('formula-unknown-name', node.name);
				this.#space(node.ws, 0);
				if (name.pivotField) out.u8(0x18).u8(0x1d).u32(name.index);
				else if (name.ixti === undefined)
					out.u8(this.#class(mode, reference) | 0x03).u32(name.index);
				else if (this.#relative) throw new XlsFormulaError('formula-not-supported-here');
				else
					out
						.u8(this.#class(mode, reference) | 0x19)
						.u16(name.ixti)
						.u16(name.index)
						.u16(0);
				return;
			}
			case 'group':
				this.#node(node.inner, mode, reference);
				this.#space(node.closeWs, 4);
				this.#space(node.ws, 2);
				out.u8(0x15);
				return;
			case 'unary':
				this.#node(node.arg, mode, false);
				this.#space(node.ws, 0);
				out.u8(node.op === '+' ? 0x12 : node.op === '-' ? 0x13 : 0x14);
				return;
			case 'binary':
				if (node.op === ':' || node.op === ',' || node.op === ' ')
					this.#referenceOperator(node, this.#class(mode, reference));
				else this.#binary(node, mode);
				return;
			case 'call':
				this.#call(node, mode, reference);
		}
	}

	/** Left-associative chains are walked iteratively, so their length costs no stack. */
	#binary(node: FormulaNode & { type: 'binary' }, mode: Mode): void {
		const chain: (FormulaNode & { type: 'binary' })[] = [];
		let left: FormulaNode = node;
		while (left.type === 'binary' && ![':', ',', ' '].includes(left.op)) {
			chain.push(left);
			left = left.left;
		}
		this.#node(left, mode, false);
		for (const item of chain.reverse()) {
			this.#node(item.right, mode, false);
			this.#space(item.ws, 0);
			this.#out.u8(BINARY[item.op]!);
		}
	}

	/** Whether a rule names the sheet it is on, which its records leave out. */
	#isOwn({ first, last, book, deleted }: SheetSpan): boolean {
		const own = this.#relative ? this.options.sheet?.toUpperCase() : undefined;
		return own !== undefined && !book && !deleted && [first, last].every((name) => name.toUpperCase() === own);
	}

	#sheets(span: SheetSpan): number {
		if (this.#relative) throw new XlsFormulaError('formula-not-supported-here', 'sheet reference');
		const ixti = this.scope.sheets(span);
		if (ixti === undefined)
			throw new XlsFormulaError('formula-unknown-sheet', `${span.first}:${span.last}`);
		return ixti;
	}

	/** Column field with its flags; relative kinds store the offset from the base cell. */
	#point(point: CellPoint): { row: number; col: number } {
		let { row, col } = point;
		if (this.#relative) {
			if (point.rowRel) row = (row - (this.options.row ?? 0)) & 0xffff;
			if (point.colRel) col = (col - (this.options.col ?? 0)) & 0xff;
		}
		return { row, col: col | (point.rowRel ? 0x8000 : 0) | (point.colRel ? 0x4000 : 0) };
	}

	#ref(node: FormulaNode & { type: 'ref' }, cls: number): void {
		const first = this.#point(node.first);
		const last = node.last && this.#point(node.last);
		const ixti = node.sheets && !this.#isOwn(node.sheets) ? this.#sheets(node.sheets) : undefined;
		this.#space(node.ws, 0);
		const out = this.#out;
		const relative =
			this.#relative &&
			(node.first.rowRel || node.first.colRel || node.last?.rowRel || node.last?.colRel);
		if (ixti !== undefined) out.u8(cls | (last ? 0x1b : 0x1a)).u16(ixti);
		else out.u8(cls | (last ? 0x05 : 0x04) | (relative ? 0x08 : 0));
		out.u16(first.row);
		if (last) out.u16(last.row);
		out.u16(first.col);
		if (last) out.u16(last.col);
	}

	/** `:`, `,` and space need their operands evaluated as references: `PtgMemFunc`. */
	#referenceOperator(node: FormulaNode & { type: 'binary' }, cls: number): void {
		if (this.#relative) throw new XlsFormulaError('formula-not-supported-here', 'reference operator');
		const body = this.#capture(() => this.#referenceTree(node));
		this.#out
			.u8(cls | 0x09)
			.u16(body.length)
			.bytes(body);
	}

	#referenceTree(node: FormulaNode): void {
		if (node.type !== 'binary' || ![':', ',', ' '].includes(node.op)) {
			if (!isReference(node)) throw new XlsFormulaError('invalid-formula', 'reference expected');
			this.#node(node, this.#array ? 'A' : 'W', true);
			return;
		}
		this.#referenceTree(node.left);
		this.#referenceTree(node.right);
		this.#space(node.ws, 0);
		this.#out.u8(BINARY[node.op]!);
	}

	#arrayConstant(node: FormulaNode & { type: 'array' }, mode: Mode): void {
		this.#space(node.ws, 0);
		const columns = node.rows[0]!.length - 1;
		const rows = node.rows.length - 1;
		// The seven unused token bytes repeat the size, as Excel leaves them.
		this.#out
			.u8(mode === 'V' ? 0x40 : 0x60)
			.u8(columns)
			.u16(rows)
			.u32(0);
		const extra = this.#extra;
		extra.u8(columns).u16(rows);
		for (const value of node.rows.flat()) {
			if (typeof value === 'number') extra.u8(0x01).f64(value);
			else if (typeof value === 'string') {
				if (value.length > 255) throw new XlsFormulaError('invalid-formula', 'string over 255 characters');
				const wide = needsWide(value);
				extra
					.u8(0x02)
					.u16(value.length)
					.u8(wide ? 1 : 0)
					.chars(value, wide);
			} else if (typeof value === 'boolean')
				extra.u8(0x04).u8(value ? 1 : 0).bytes(new Uint8Array(7));
			else extra.u8(0x10).u8(value.error).bytes(new Uint8Array(7));
		}
	}

	/** Class context of an argument: whether references stay references, and the mode of values. */
	#argument(type: XlsArgumentType, mode: Mode, own: number): { mode: Mode; reference: boolean } {
		const local: Mode = this.#array ? 'A' : 'W';
		const reference = !VALUE_ONLY.has(type);
		switch (type) {
			case 'A':
			case 'Q':
				return { mode: 'A', reference };
			case 'P':
			case 'U':
				return { mode: 'V', reference };
			case 'L':
			case 'T':
				return { mode: local, reference };
			case 'K':
			case 'R':
			case 'F':
				return { mode: mode === 'A' ? 'A' : local, reference };
			default:
				// A function that returns a reference evaluates its values singly.
				return { mode: own === REF_CLASS ? 'W' : mode, reference };
		}
	}

	#call(node: FormulaNode & { type: 'call' }, mode: Mode, reference: boolean): void {
		const name = node.name.toUpperCase().replace(/^_XLFN\./, '');
		const signature = XLS_FUNCTION_SIGNATURES.get(name);
		const { args } = node;
		if (!signature) {
			this.#userCall(node, name, mode, reference);
			return;
		}
		if (args.length < signature.min || args.length > signature.max)
			throw new XlsFormulaError('formula-argument-count', name);
		if (signature.volatile) this.#volatile = true;
		let own = CLASS[mode];
		if (signature.returns === 'reference' && reference) own = REF_CLASS;
		else if (signature.returns === 'array' && mode === 'W') own = 0x60;
		const parts = args.map((arg, i) => {
			const type = argumentType(signature, i);
			if (type === 'F' && arg.type !== 'missing' && !isReference(arg))
				throw new XlsFormulaError('invalid-formula', `${name} needs a reference`);
			const context = this.#argument(type, mode, own);
			return this.#capture(() => this.#node(arg, context.mode, context.reference));
		});
		const out = this.#out;
		if (name === 'IF' || name === 'CHOOSE') this.#branches(name, parts, node.closeWs);
		else {
			for (const part of parts) out.bytes(part);
			this.#space(node.closeWs, 4);
		}
		this.#space(node.ws, 0);
		if (name === 'SUM' && args.length === 1 && !node.ws && !node.closeWs && own !== REF_CLASS) {
			out.u8(0x19).u8(0x10).u16(0);
			return;
		}
		if (signature.fixed) out.u8(own | 0x01).u16(signature.id);
		else
			out
				.u8(own | 0x02)
				.u8(args.length)
				.u16(signature.id);
	}

	/** `PtgAttrIf`/`PtgAttrChoose` jumps over the branches that are not taken. */
	#branches(name: string, parts: readonly Uint8Array[], closeWs: string): void {
		const out = this.#out;
		const [selector, ...branches] = parts as [Uint8Array, ...Uint8Array[]];
		out.bytes(selector);
		const close = this.#capture(() => this.#space(closeWs, 4));
		const last = branches.length - 1;
		const bodies = branches.map((branch, i) =>
			i === last ? new ByteWriter().bytes(branch).bytes(close).done() : branch,
		);
		if (name === 'IF') out.u8(0x19).u8(0x02).u16(bodies[0]!.length + 4);
		else {
			out.u8(0x19).u8(0x04).u16(bodies.length);
			let offset = (bodies.length + 1) * 2;
			for (const body of bodies) {
				out.u16(offset);
				offset += body.length + 4;
			}
			out.u16(offset);
		}
		bodies.forEach((body, i) => {
			// From the end of this jump to the last byte of the 4-byte PtgFuncVar.
			const rest = bodies.slice(i + 1).reduce((sum, next) => sum + next.length + 4, 0);
			out
				.bytes(body)
				.u8(0x19)
				.u8(0x08)
				.u16(rest + 3);
		});
	}

	/** Newer functions, add-in functions and macros: `PtgFuncVar` 255 with the name as first operand. */
	#userCall(node: FormulaNode & { type: 'call' }, name: string, mode: Mode, reference: boolean): void {
		if (node.args.length > 29) throw new XlsFormulaError('formula-argument-count', name);
		const out = this.#out;
		const macro = this.scope.macro(node.name);
		if (this.#relative && macro !== undefined)
			throw new XlsFormulaError('formula-not-supported-here', name);
		const signature = macro === undefined ? XLS_FUTURE_FUNCTIONS.get(name) : undefined;
		if (macro !== undefined) out.u8(0x23).u32(macro);
		else if (signature) {
			if (node.args.length < signature.min || node.args.length > signature.max)
				throw new XlsFormulaError('formula-argument-count', name);
			out.u8(0x23).u32(this.scope.future(name));
		}
		else if (XLS_ADDIN_FUNCTIONS.has(name)) {
			if (this.#relative) throw new XlsFormulaError('formula-not-supported-here', name);
			const { ixti, index } = this.scope.addin(name);
			out.u8(0x39).u16(ixti).u16(index).u16(0);
		} else throw new XlsFormulaError('formula-unknown-function', node.name);
		node.args.forEach((arg, i) => {
			const type = signature ? namedArgumentType(signature, i) : 'R';
			if (type === 'F' && !isReference(arg)) throw new XlsFormulaError('invalid-formula', `${name} needs a reference`);
			const context = this.#argument(type, mode, 0);
			this.#node(arg, context.mode, context.reference);
		});
		this.#space(node.closeWs, 4);
		this.#space(node.ws, 0);
		out
			.u8((name === 'ANCHORARRAY' && reference ? REF_CLASS : CLASS[mode]) | 0x02)
			.u8(node.args.length + 1)
			.u16(255);
	}
}
