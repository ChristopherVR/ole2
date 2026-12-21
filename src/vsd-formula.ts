/** Token stream of a stored ShapeSheet formula: enough to find its references and to evaluate
 * plain arithmetic. Formulas are stored in postfix order and end with 0xfe. */
import { dataView } from './vsd-chunks.js';
import { VsdError } from './vsd-reader.js';

/** A cell of one sheet: ShapeSheet section, row and cell number. */
export interface VsdCellAddress {
	readonly section: number;
	readonly row: number;
	readonly cell: number;
	/** Shape id of another sheet on the page; undefined means the formula's own sheet. */
	readonly sheet?: number;
}

type Token =
	| { readonly kind: 'number'; readonly value: number }
	| { readonly kind: 'reference'; readonly address: VsdCellAddress }
	| { readonly kind: 'operator'; readonly code: number }
	| { readonly kind: 'function'; readonly code: number }
	| { readonly kind: 'group' }
	| { readonly kind: 'opaque' };

const END = 0xfe;
const FUNCTION_SQRT = 0x11;
const FUNCTION_ATAN2 = 0x12;
const FUNCTION_GUARD = 0x41;

/** Rows of the object section that hold whole-shape cells. */
export const VSD_OBJECT_SECTION = 1;
export const VSD_ROW_TRANSFORM = 1;
export const VSD_ROW_ENDPOINTS = 4;
export const VSD_ROW_TEXT_TRANSFORM = 0x0c;
export const VSD_FIRST_GEOMETRY_SECTION = 0x0a;
export const VSD_LAST_GEOMETRY_SECTION = 0xee;

/** Whole-shape cells are numbered through their rows in a local reference. */
function localAddress(cell: number): VsdCellAddress | undefined {
	const section = VSD_OBJECT_SECTION;
	if (cell <= 9) return { section, row: VSD_ROW_TRANSFORM, cell };
	if (cell >= 0x0a && cell <= 0x0d) return { section, row: VSD_ROW_ENDPOINTS, cell: cell - 0x0a };
	if (cell >= 0x1d && cell <= 0x23) {
		return { section, row: VSD_ROW_TEXT_TRANSFORM, cell: cell - 0x1d };
	}
	return undefined;
}

/** Decode a formula; undefined when it holds a token this library cannot walk past. */
export function readVsdFormula(formula: Uint8Array): Token[] | undefined {
	const view = dataView(formula);
	const tokens: Token[] = [];
	let cursor = 0;
	const need = (length: number): boolean => formula.length - cursor >= length;
	while (cursor < formula.length) {
		const code = formula[cursor++]!;
		if (code === END) return cursor === formula.length ? tokens : undefined;
		if (code >= 0x20 && code < 0x60) {
			if (!need(8)) return undefined;
			tokens.push({ kind: 'number', value: view.getFloat64(cursor, true) });
			cursor += 8;
		} else if (code === 0x62) {
			if (!need(2)) return undefined;
			tokens.push({ kind: 'number', value: view.getUint16(cursor, true) });
			cursor += 2;
		} else if (code === 0x60) {
			// A string: character count, UTF-16 text and a terminating zero.
			if (!need(1) || !need(3 + formula[cursor]! * 2)) return undefined;
			tokens.push({ kind: 'opaque' });
			cursor += 3 + formula[cursor]! * 2;
		} else if (code >= 0x03 && code <= 0x07) {
			tokens.push({ kind: 'operator', code });
		} else if (code === 0xe4) {
			tokens.push({ kind: 'group' });
		} else if (code === 0x75) {
			if (!need(4) || formula[cursor + 1] || formula[cursor + 2]) return undefined;
			const address = localAddress(formula[cursor]!);
			tokens.push(address ? { kind: 'reference', address } : { kind: 'opaque' });
			cursor += 4;
		} else if (code === 0x72) {
			if (!need(7)) return undefined;
			const row = view.getUint32(cursor, true);
			const section = formula[cursor + 4]!;
			tokens.push({ kind: 'reference', address: { section, row, cell: formula[cursor + 5]! } });
			cursor += 7;
		} else if (code === 0x74) {
			if (!need(8) || formula[cursor + 1] || formula[cursor + 2]) return undefined;
			const address = localAddress(formula[cursor]!);
			const sheet = view.getUint32(cursor + 4, true);
			tokens.push(
				address ? { kind: 'reference', address: { ...address, sheet } } : { kind: 'opaque' },
			);
			cursor += 8;
		} else if (code === 0x80 || code === 0x7a || code === 0x7b || code === 0x81) {
			// 0x7b and 0x81 carry an argument count before the function number.
			const at = cursor + (code === 0x7b || code === 0x81 ? 4 : 0);
			if (formula.length - at < 4) return undefined;
			const fn = view.getUint16(at, true);
			tokens.push(code === 0x80 ? { kind: 'function', code: fn } : { kind: 'opaque' });
			cursor = at + 4;
		} else if (code === 0x8d) {
			if (!need(4)) return undefined;
			tokens.push({ kind: 'opaque' });
			cursor += 4;
		} else {
			return undefined;
		}
	}
	return undefined;
}

export function sameVsdAddress(a: VsdCellAddress, b: VsdCellAddress): boolean {
	return a.section === b.section && a.row === b.row && a.cell === b.cell;
}

/** Evaluate plain arithmetic, square root, arc tangent and GUARD over double values. */
export function evaluateVsdFormula(
	tokens: readonly Token[],
	read: (address: VsdCellAddress) => number,
): number {
	const stack: number[] = [];
	const pop = (): number => {
		const value = stack.pop();
		if (value === undefined) throw new VsdError('formula-stack');
		return value;
	};
	for (const token of tokens) {
		if (token.kind === 'number') stack.push(token.value);
		else if (token.kind === 'reference') stack.push(read(token.address));
		else if (token.kind === 'group') continue;
		else if (token.kind === 'operator') {
			const right = pop();
			const left = pop();
			if (token.code === 3) stack.push(left + right);
			else if (token.code === 4) stack.push(left - right);
			else if (token.code === 5) stack.push(left * right);
			else if (token.code === 6) stack.push(left / right);
			else stack.push(left ** right);
		} else if (token.kind === 'function' && token.code === FUNCTION_GUARD) {
			stack.push(pop());
		} else if (token.kind === 'function' && token.code === FUNCTION_SQRT) {
			stack.push(Math.sqrt(pop()));
		} else if (token.kind === 'function' && token.code === FUNCTION_ATAN2) {
			const x = pop();
			stack.push(Math.atan2(pop(), x));
		} else {
			throw new VsdError('unsupported-dependent-formula');
		}
	}
	const result = pop();
	if (stack.length || !Number.isFinite(result)) throw new VsdError('formula-result');
	return result;
}
