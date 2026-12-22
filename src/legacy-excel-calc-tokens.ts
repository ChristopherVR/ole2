/**
 * BIFF8 token streams as expression trees for the formula calculator. The
 * token classes (reference, value, array) are kept: they decide where Excel
 * picks one cell of a range and where it calculates with all of it.
 *
 * @module legacy-excel-calc-tokens
 */
import { errorOf, Matrix, XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { XLS_FUNCTIONS, XLS_USER_FUNCTION_ID } from './legacy-excel-workbook-functions.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

export type TokenClass = 'R' | 'V' | 'A';

/** Corner of a reference: raw row and column with their relative flags. */
export interface Corner {
	row: number;
	col: number;
	rowRel: boolean;
	colRel: boolean;
	/** Offsets from the formula's cell instead of positions. */
	offset: boolean;
}

export type CalcNode =
	| { type: 'value'; value: Scalar }
	| { type: 'missing' }
	| { type: 'array'; value: Matrix; cls: TokenClass }
	| { type: 'ref'; first: Corner; last: Corner; ixti?: number; tab?: number; cls: TokenClass }
	| { type: 'refError' }
	| { type: 'name'; index: number; ixti?: number; cls: TokenClass }
	/** `user` marks functions of VBA projects and add-ins. */
	| { type: 'call'; name: string; user?: boolean; args: CalcNode[]; cls: TokenClass }
	| { type: 'group'; inner: CalcNode }
	| { type: 'unary'; op: '+' | '-' | '%'; arg: CalcNode }
	| { type: 'binary'; op: string; left: CalcNode; right: CalcNode };

/** Tree depth and size a formula may have; both exceed what Excel can store. */
const MAX_DEPTH = 1200;

const BINARY = ['+', '-', '*', '/', '^', '&', '<', '<=', '=', '>=', '>', '<>', ' ', ',', ':'];

const corner = (row: number, field: number, offset: boolean): Corner => ({
	row,
	col: field & 0xff,
	rowRel: (field & 0x8000) !== 0,
	colRel: (field & 0x4000) !== 0,
	offset,
});

/**
 * Parse tokens. `relative` marks shared formulas and names, whose sheet
 * references are offsets too. `functionName` resolves the operand that names
 * an add-in or newer function.
 */
export function parseCalcTokens(
	rgce: Uint8Array,
	extraData: Uint8Array,
	relative: boolean,
	functionName: (index: number, ixti?: number) => { name: string; user?: boolean } | undefined,
): CalcNode {
	const r = new ByteReader(rgce);
	const extra = new ByteReader(extraData);
	const stack: { node: CalcNode; depth: number }[] = [];
	const fail = (reason: string): never => {
		throw new XlsUncalculated(reason);
	};
	const pop = (): CalcNode => {
		const top = stack.pop();
		if (!top) return fail('damaged-formula');
		deepest = Math.max(deepest, top.depth);
		return top.node;
	};
	let deepest = 0;
	const push = (node: CalcNode): void => {
		if (deepest + 1 > MAX_DEPTH) fail('formula-too-deep');
		stack.push({ node, depth: deepest + 1 });
		deepest = 0;
	};
	const call = (name: string, argc: number, cls: TokenClass): void => {
		const args: CalcNode[] = [];
		for (let i = 0; i < argc; i++) args.push(pop());
		args.reverse();
		push({ type: 'call', name, args, cls });
	};
	while (r.remaining > 0) {
		const ptg = r.u8();
		if (ptg >= 0x03 && ptg <= 0x11) {
			const right = pop();
			const left = pop();
			push({ type: 'binary', op: BINARY[ptg - 3]!, left, right });
			continue;
		}
		switch (ptg) {
			case 0x12:
			case 0x13:
			case 0x14:
				push({ type: 'unary', op: ptg === 0x12 ? '+' : ptg === 0x13 ? '-' : '%', arg: pop() });
				continue;
			case 0x15:
				push({ type: 'group', inner: pop() });
				continue;
			case 0x16:
				push({ type: 'missing' });
				continue;
			case 0x17:
				push({ type: 'value', value: r.shortXlString() });
				continue;
			case 0x18:
				// `PtgSxName`: a field of a pivot table.
				if (r.u8() !== 0x1d) fail('unknown-token');
				push({ type: 'name', index: r.u32() + 1, cls: 'V' });
				continue;
			case 0x19: {
				const flags = r.u8();
				if (flags & 0x04) r.skip((r.u16() + 1) * 2);
				else r.skip(2);
				if (flags & 0x10) call('SUM', 1, 'V');
				continue;
			}
			case 0x1c:
				push({ type: 'value', value: errorOf(BIFF_ERRORS[r.u8()] ?? '#N/A') });
				continue;
			case 0x1d:
				push({ type: 'value', value: r.u8() !== 0 });
				continue;
			case 0x1e:
				push({ type: 'value', value: r.u16() });
				continue;
			case 0x1f:
				push({ type: 'value', value: r.f64() });
				continue;
		}
		if (ptg < 0x20 || ptg > 0x7f) fail(ptg === 0x02 ? 'data-table' : 'unknown-token');
		const cls: TokenClass = ptg < 0x40 ? 'R' : ptg < 0x60 ? 'V' : 'A';
		switch (ptg & 0x1f) {
			case 0x00:
				r.skip(7);
				push({ type: 'array', value: arrayConstant(extra), cls });
				break;
			case 0x01: {
				const info = XLS_FUNCTIONS.get(r.u16());
				if (!info || info.argc < 0) return fail('unknown-function');
				call(info.name, info.argc, cls);
				break;
			}
			case 0x02: {
				const argc = r.u8() & 0x7f;
				const id = r.u16();
				if (id === XLS_USER_FUNCTION_ID) {
					if (argc < 1) fail('damaged-formula');
					const args: CalcNode[] = [];
					for (let i = 0; i < argc; i++) args.push(pop());
					args.reverse();
					const target = args.shift()!;
					const found = target.type === 'name' ? functionName(target.index, target.ixti) : undefined;
					if (found === undefined) return fail('user-defined-function');
					push({ type: 'call', ...found, args, cls });
				} else {
					const info = id & 0x8000 ? undefined : XLS_FUNCTIONS.get(id);
					if (!info) return fail('unknown-function');
					call(info.name, argc, cls);
				}
				break;
			}
			case 0x03:
				push({ type: 'name', index: r.u32(), cls });
				break;
			case 0x04:
			case 0x0c: {
				const at = corner(r.u16(), r.u16(), relative || (ptg & 0x1f) === 0x0c);
				push({ type: 'ref', first: at, last: at, cls });
				break;
			}
			case 0x05:
			case 0x0d: {
				const [top, bottom, left, right] = [r.u16(), r.u16(), r.u16(), r.u16()];
				const offset = relative || (ptg & 0x1f) === 0x0d;
				push({ type: 'ref', first: corner(top, left, offset), last: corner(bottom, right, offset), cls });
				break;
			}
			case 0x06:
				r.skip(6);
				extra.skip(extra.u16() * 8);
				break;
			case 0x07:
			case 0x08:
				r.skip(6);
				break;
			case 0x09:
				r.skip(2);
				break;
			case 0x0a:
			case 0x0b:
				r.skip((ptg & 0x1f) === 0x0a ? 4 : 8);
				push({ type: 'refError' });
				break;
			case 0x19: {
				const ixti = r.u16();
				const index = r.u16();
				r.skip(2);
				push({ type: 'name', index, ixti, cls });
				break;
			}
			case 0x1a: {
				const ixti = r.u16();
				const at = corner(r.u16(), r.u16(), relative);
				push({ type: 'ref', first: at, last: at, ixti, cls });
				break;
			}
			case 0x1b: {
				const ixti = r.u16();
				const [top, bottom, left, right] = [r.u16(), r.u16(), r.u16(), r.u16()];
				push({
					type: 'ref',
					first: corner(top, left, relative),
					last: corner(bottom, right, relative),
					ixti,
					cls,
				});
				break;
			}
			case 0x1c:
			case 0x1d:
				r.skip((ptg & 0x1f) === 0x1c ? 6 : 10);
				push({ type: 'refError' });
				break;
			default:
				fail('unknown-token');
		}
	}
	if (r.remaining < 0 || stack.length !== 1) fail('damaged-formula');
	return stack[0]!.node;
}

function arrayConstant(extra: ByteReader): Matrix {
	const cols = extra.u8() + 1;
	const rows = extra.u16() + 1;
	if (rows * cols > extra.remaining) throw new XlsUncalculated('damaged-formula');
	return Matrix.of(rows, cols, () => {
		const type = extra.u8();
		if (type === 0x01) return extra.f64();
		if (type === 0x02) return extra.xlString();
		const value = extra.u8();
		extra.skip(7);
		if (type === 0x04) return value !== 0;
		return type === 0x10 ? errorOf(BIFF_ERRORS[value] ?? '#N/A') : null;
	});
}
