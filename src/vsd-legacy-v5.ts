/** Records of Visio 5, given the layout of Visio 2000.
 *
 * Both versions keep the same records and formulas. Version 5 holds ids, text numbers and sizes in
 * 16 bits, and lacks some fields. The layouts were found by comparing two drawings that libvisio
 * publishes in both versions; the values for missing fields are those that Visio 2000 writes. */
import { VsdError } from './vsd-reader.js';

const END = 0xfe;
const UNKNOWN_TOKEN = 0xff;
/** Stands where a longer reference was before. */
const FILLER = 0xf0;
const BLOCK_HEAD = 4;
const ZERO = (count: number): string => '00'.repeat(count);

/** Steps to build a record: copy a number of bytes, add bytes given in hexadecimal, widen a
 * number (`u` unsigned, `s` with its sign), or copy a value with its unit (`v`). */
type Step = number | string;

interface Layout {
	/** What stands in front of the flag. */
	readonly steps: readonly Step[];
	/** Bytes of the cell mask, before and after. */
	readonly mask: readonly [old: number, next: number];
}

const values = (count: number): Step[] => new Array<Step>(count).fill('v');
const same = (count: number, rest = 0): Layout => ({
	steps: [...values(count), ...(rest ? [rest] : [])],
	mask: [1, 1],
});

const LAYOUTS: Readonly<Record<number, Layout>> = {
	0x82: { steps: ['v', 'v', 2], mask: [1, 1] },
	0x84: { steps: [12], mask: [1, 4] },
	// Line: weight, colour, pattern, rounding, arrows.
	0x85: { steps: [10, ZERO(4), 14, '0000'], mask: [1, 4] },
	0x86: { steps: [1, ZERO(4), 1, ZERO(4), 2, ZERO(4), 1, ZERO(4), 1], mask: [1, 2] },
	0x87: {
		steps: [38, ZERO(4), '3f000000000000e03f', '200000e0ffffffef41', ZERO(6)],
		mask: [1, 4],
	},
	0x88: { steps: [3, '0000'], mask: [1, 1] },
	0x89: { steps: [1], mask: [1, 1] },
	0x8a: same(2),
	0x8b: same(2),
	0x8c: same(3),
	0x90: same(6),
	0x92: { steps: [98, ZERO(26)], mask: [4, 6] },
	0x93: { steps: [3, '00'], mask: [1, 2] },
	0x94: { steps: ['u', 3, ZERO(4), 15, ZERO(4)], mask: [2, 4] },
	0x95: { steps: ['u', 55, '00feffffff', ZERO(4)], mask: [1, 4] },
	// Tab stops: first character, how many, and room for 2 or 10 with place, alignment and leader.
	0x96: { steps: [2, '0000', 23], mask: [1, 1] },
	0x97: { steps: [2, '0000', 111], mask: [4, 4] },
	0x98: { steps: [59], mask: [2, 2] },
	0x99: { steps: [18, ZERO(20), 'feffffff', '0000'], mask: [1, 3] },
	0x9b: { steps: [66], mask: [2, 2] },
	0x9c: { steps: [66], mask: [2, 2] },
	0x9d: same(4),
	0x9e: same(6),
	0x9f: same(6),
	0xa0: { steps: [20], mask: [3, 3] },
	0xa2: { steps: [38], mask: [2, 2] },
	0xa1: { steps: ['u', 1, '0000', 'v', '00e8feffffff', ZERO(4), ZERO(7)], mask: [1, 2] },
	0xa3: { steps: ['s', 's', 's', 's', 12], mask: [1, 1] },
	0xa4: { steps: [8, 'u', 'feffffff', 2], mask: [4, 4] },
	0xa5: { steps: [44], mask: [1, 1] },
	0xa6: { steps: [26], mask: [1, 1] },
	0xa7: { steps: ['s'], mask: [1, 1] },
	0xa8: { steps: ['s', 's', 1, ZERO(4), 7, 'fdffffff', 4], mask: [2, 4] },
	0xa9: { steps: ['s', 's', 's', 13], mask: [1, 2] },
	0xaa: { steps: [40, 's'], mask: [2, 2] },
	0xb4: { steps: ['v', 's'], mask: [1, 1] },
	0xb6: { steps: ['v', 's', 's', 's', 'u', 6], mask: [2, 4] },
	0xb9: { steps: [18, ZERO(20), 'feffffff', '0000'], mask: [1, 3] },
	0xb7: { steps: [76], mask: [2, 2] },
	0xba: { steps: [54, 's'], mask: [1, 1] },
	0xbb: { steps: [54, 's'], mask: [1, 1] },
	// Hyperlink: four texts and the frame, switches, a number and the picture.
	0xb8: { steps: ['s', 's', 's', 's', 's', 10, 's', 8], mask: [3, 3] },
};

const isText = (unit: number | undefined): boolean => unit === 0xe7 || unit === 0xe8;
const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

function fromHex(text: string): Uint8Array {
	return Uint8Array.from(text.match(/../g) ?? [], (pair) => Number.parseInt(pair, 16));
}

function concat(parts: readonly Uint8Array[]): Uint8Array {
	const result = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		result.set(part, at);
		at += part.length;
	}
	return result;
}

/** Numbers from 0xfff0 on have a meaning of their own, such as none or inherited. */
function wide(value: number, signed: boolean): Uint8Array {
	const result = new Uint8Array(4);
	viewOf(result).setUint32(0, signed && value >= 0xfff0 ? value + 0xffff0000 : value, true);
	return result;
}

/** Bytes behind a token whose operand did not change. */
function plainOperand(code: number): number | undefined {
	if (code === 0x29) return 10;
	if (code >= 0x20 && code < 0x60) return 8;
	if (code < 0x20 || code === 0x90 || code === 0x93 || code === 0xe4 || code === 0xe5 || code === FILLER) return 0;
	return code === 0x61 ? 1 : code === 0x62 ? 2 : undefined;
}

/** Operands that were widened: `u` and numbers as in a step, `r` a number with a kind on top, and
 * `b` a count in one byte. */
const OPERANDS: Readonly<Record<number, readonly (number | 'u' | 'r' | 'b')[]>> = {
	0x70: ['u', 'u', 3],
	0x72: ['u', 3],
	0x74: ['r', 'u'],
	0x75: ['r'],
	0x7a: ['r'],
	0x7b: ['b', 'r'],
	0x80: ['r'],
	0x81: ['b', 'r'],
	0x91: ['b'],
	0x92: ['b'],
};
const isJump = (code: number): boolean => code >= 0xa0 && code <= 0xa3;

/** A formula with the operands of Visio 2000. */
export function widenVsd5Formula(formula: Uint8Array): Uint8Array {
	const view = viewOf(formula);
	const parts: { at: number; end: number; bytes: Uint8Array; jump: boolean }[] = [];
	const fail = (): never => {
		throw new VsdError('unsupported-legacy-formula');
	};
	let at = 0;
	while (formula[at] !== END) {
		const code = formula[at] ?? fail();
		const plain = plainOperand(code);
		const operands = OPERANDS[code];
		const pieces = [formula.subarray(at, at + 1)];
		let end = at + 1;
		if (plain !== undefined || code === 0x60) {
			end += plain ?? 2 + (formula[at + 1] ?? 0);
			pieces.push(formula.subarray(at + 1, end));
		} else if (operands || isJump(code)) {
			for (const operand of operands ?? (['u'] as const)) {
				const size = typeof operand === 'number' ? operand : operand === 'b' ? 1 : 2;
				if (end + size >= formula.length) fail();
				if (typeof operand === 'number') pieces.push(formula.subarray(end, end + size));
				else if (operand === 'b') pieces.push(wide(formula[end]!, false));
				else {
					const value = view.getUint16(end, true);
					const number = operand === 'r' ? (value & 0xfff) + (value >>> 12) * 2 ** 28 : value;
					pieces.push(wide(number, false));
				}
				end += size;
			}
		} else fail();
		if (end >= formula.length) fail();
		parts.push({ at, end, bytes: concat(pieces), jump: isJump(code) });
		at = end;
	}
	for (const part of parts) {
		if (!part.jump) continue;
		// Jumps count bytes from their own token on.
		const target = part.at + view.getUint16(part.at + 1, true);
		if (target !== at && !parts.some((item) => item.at === target)) fail();
		const distance = parts
			.filter((item) => item.at >= part.at && item.end <= target)
			.reduce((sum, item) => sum + item.bytes.length, 0);
		viewOf(part.bytes).setUint32(1, distance, true);
	}
	return concat([...parts.map(({ bytes }) => bytes), formula.subarray(at)]);
}

/** A formula that cannot be followed is reported where it is asked for, not when a file opens:
 * its place is taken by a token that no version has. */
function formulaOf(body: Uint8Array): Uint8Array {
	try {
		return widenVsd5Formula(body);
	} catch (error) {
		if (!(error instanceof VsdError)) throw error;
		return Uint8Array.of(UNKNOWN_TOKEN, END);
	}
}

/** Records whose constants version 6 marks in the mask. Version 5 spells them out as formulas. */
const MARKED = new Set([0xa1, 0xa8, 0xb4, 0xb6]);

/** Whether a formula is no more than a number, a text or a switch. */
function isConstant(formula: Uint8Array): boolean {
	const code = formula[0];
	if (code === undefined || code >= 0x90) return false;
	const size = code === 0x60 ? 2 + (formula[1] ?? 0) : plainOperand(code);
	return !!size && formula[1 + size] === END;
}

/** Formulas, errors and dependents that follow the values of a record. */
function widenBlocks(data: Uint8Array, start: number, marks?: Uint8Array): Uint8Array[] {
	const view = viewOf(data);
	const parts: Uint8Array[] = [];
	for (let at = start; at < data.length; ) {
		if (data.length - at < BLOCK_HEAD) throw new VsdError('cell-block-bounds');
		const length = view.getUint16(at, true);
		if (length < BLOCK_HEAD || length > data.length - at) throw new VsdError('cell-block-bounds');
		const kind = data[at + 2]!;
		const body = data.subarray(at + BLOCK_HEAD, at + length);
		const cell = data[at + 3]!;
		if (kind === 2 && marks && cell >>> 3 < marks.length && isConstant(body) && body[0] !== 0x60) {
			marks[cell >>> 3]! |= 1 << (cell & 7);
			at += length;
			continue;
		}
		let next: Uint8Array;
		if (kind === 2) next = formulaOf(body);
		else if (kind === 3) {
			// Sheet, row, section and cell of each formula that uses this cell. An unused entry has none.
			const entries: Uint8Array[] = [];
			for (let i = 0; i + 6 <= body.length; i += 6) {
				entries.push(
					wide(viewOf(body).getUint16(i, true), true),
					wide(viewOf(body).getUint16(i + 2, true), true),
					body.subarray(i + 4, i + 6),
				);
			}
			next = concat(entries);
		} else if (kind === 1) next = body;
		else throw new VsdError('unsupported-legacy-block');
		parts.push(wide(6 + next.length, false), data.subarray(at + 2, at + BLOCK_HEAD), next);
		at += length;
	}
	return parts;
}

const FIELD = 0xa1;
const LINE = 0x85;
const ARROW_SIZE = 24;
/** Number of the format of a field, which version 5 has only as a constant formula. */
const FIELD_FORMAT = 26;

/** A small number that the formula of a cell consists of, or zero. */
function constantByte(data: Uint8Array, start: number, cell: number): number {
	for (let at = start; at + BLOCK_HEAD <= data.length; at += viewOf(data).getUint16(at, true)) {
		const formula = data.subarray(at + BLOCK_HEAD);
		if (data[at + 2] === 2 && data[at + 3] === cell && formula[0] === 0x62) return formula[1] ?? 0;
	}
	return 0;
}

/** A record of version 5 with the layout of version 6. */
export function widenVsd5Record(type: number, data: Uint8Array): Uint8Array {
	const layout = LAYOUTS[type];
	if (!layout) return data;
	const view = viewOf(data);
	const parts: Uint8Array[] = [];
	let at = 0;
	const take = (count: number): Uint8Array => {
		if (at + count > data.length) throw new VsdError('record-bounds');
		at += count;
		return data.subarray(at - count, at);
	};
	for (const step of layout.steps) {
		if (typeof step === 'number') parts.push(take(step));
		else if (step === 'u' || step === 's') {
			take(2);
			parts.push(wide(view.getUint16(at - 2, true), step === 's'));
		} else if (step === 'v') {
			const value = new Uint8Array(take(9));
			if (isText(value[0])) value.set(wide(viewOf(value).getUint16(1, true), true), 1);
			parts.push(value);
		} else parts.push(fromHex(step));
	}
	// A record may end in front of its flag.
	if (at === data.length) return concat(parts);
	const [old, next] = layout.mask;
	const mask = new Uint8Array(1 + next);
	mask.set(take(1 + old));
	const blocks = widenBlocks(data, at, MARKED.has(type) ? mask.subarray(1) : undefined);
	const values = concat(parts);
	if (type === FIELD) values[FIELD_FORMAT] = constantByte(data, at, 6);
	// One size serves the arrows of both ends.
	if (type === LINE) values[ARROW_SIZE + 4] = values[ARROW_SIZE]!;
	return concat([values, mask, ...blocks]);
}

/** Names of rows or sheets: version 5 has the number of the text and an id for each. */
export function widenVsd5Names(data: Uint8Array, flag: number): Uint8Array {
	const view = viewOf(data);
	const count = data.length < 2 ? 0 : view.getUint16(0, true);
	if (2 + count * 4 > data.length) throw new VsdError('record-bounds');
	const result = new Uint8Array(4 + count * 13);
	const entries = viewOf(result);
	entries.setUint32(0, count, true);
	for (let i = 0; i < count; i++) {
		const name = view.getUint16(2 + i * 4, true);
		const at = 4 + i * 13;
		[name, name, view.getUint16(4 + i * 4, true)].forEach((value, n) =>
			entries.setUint32(at + n * 4, value, true),
		);
		result[at + 12] = flag;
	}
	return result;
}

/** Texts of the string table, in a code page: how often each is used, and its characters. Like a
 * list, the table ends in a directory of types and offsets, in reverse order, their number and the
 * end of the texts. */
export function readVsd5Strings(data: Uint8Array): { uses: number; text: Uint8Array }[] {
	const view = viewOf(data);
	if (data.length < 8) throw new VsdError('string-bounds');
	const count = view.getUint16(data.length - 4, true);
	const end = view.getUint16(data.length - 2, true);
	const directory = data.length - 4 - count * 4;
	if (directory < end) throw new VsdError('string-bounds');
	const offsets = Array.from({ length: count }, (_, i) =>
		view.getUint16(directory + (count - 1 - i) * 4 + 2, true),
	);
	const sorted = [...offsets, end].sort((a, b) => a - b);
	const nextOf = new Map(sorted.map((offset, i) => [offset, sorted[i + 1] ?? end]));
	return offsets.map((offset) => {
		if (offset < 4 || offset > end) throw new VsdError('string-bounds');
		// Texts start at a multiple of four, but the offsets leave the padding out.
		const entry = data.subarray((offset + 3) & ~3, nextOf.get(offset));
		if (entry.length < 2) return { uses: 0, text: entry.subarray(0, 0) };
		const stop = entry.indexOf(0, 2);
		return {
			uses: viewOf(entry).getUint16(0, true),
			text: entry.subarray(2, stop < 0 ? entry.length : stop),
		};
	});
}

/** Length of a window from version 6 on, without the path of a stencil. */
export const VSD_WINDOW_LENGTH = 227;
const OLD_WINDOW = 122;
const PAGE_WINDOW = 0x15;
/** Parts of a window that only moved: from, to and length. */
const WINDOW_PARTS: readonly (readonly [from: number, to: number, length: number])[] = [
	[0, 0, 4],
	// The page, position and size, and how it is docked.
	[4, 6, 2],
	[8, 14, 10],
	[18, 24, 2],
	[20, 28, 2],
	// Zoom, the centre of the view, rulers, grid and what shapes snap to.
	[22, 30, 24],
	[46, 54, 30],
	[76, 86, 2],
	[102, 203, 2],
	[110, 213, 1],
];

/** A window with the layout of version 6; the path of a stencil follows in both. */
export function widenVsd5Window(data: Uint8Array): Uint8Array {
	if (data.length < OLD_WINDOW) throw new VsdError('record-bounds');
	const result = new Uint8Array(VSD_WINDOW_LENGTH + data.length - OLD_WINDOW);
	for (const [from, to, length] of WINDOW_PARTS) result.set(data.subarray(from, from + length), to);
	// The number of a window that is not there.
	if (data[18] === 0xff && data[19] === 0xff) result.fill(0xff, 24, 28);
	if (data[2] === PAGE_WINDOW) {
		// Settings that are new since, as a new window has them.
		result[90] = 0x22;
		result.set([0xff, 0x3f, 1], 175);
	}
	result.set(data.subarray(OLD_WINDOW), VSD_WINDOW_LENGTH);
	return result;
}
