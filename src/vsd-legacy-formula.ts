/** Formulas of Visio 2000 use the tokens of version 11, but hold strings in a code page. */
import { VsdError } from './vsd-reader.js';

const STRING = 0x60;
/** A string with a length of four bytes. */
const LONG_STRING = 0x69;
const GUID = 0x5f;
const END = 0xfe;
const MAX_SHORT = 0xff;

/** Bytes behind a token, for those of a fixed size. */
function operandSize(code: number): number | undefined {
	if (code === 0x29) return 10;
	if (code === GUID) return 16;
	if (code >= 0x20 && code < 0x60) return 8;
	if (code < 0x20 || code === 0x90 || code === 0x93 || code === 0xe4 || code === 0xe5 || code === 0xf0) return 0;
	if ((code >= 0xa0 && code <= 0xa3) || code === 0x91 || code === 0x92) return 4;
	switch (code) {
		case 0x61:
			return 1;
		case 0x62:
			return 2;
		case 0x75:
		case 0x7a:
		case 0x80:
		case 0x8d:
			return 4;
		case 0x72:
			return 7;
		case 0x74:
		case 0x7b:
		case 0x81:
			return 8;
		case 0x70:
			return 11;
		case 0x76:
			return 17;
		default:
			return undefined;
	}
}

/** Where a reference holds its row and, five bytes on at most, its section. */
const ROW_AT: Readonly<Record<number, readonly [row: number, section: number]>> = {
	0x72: [1, 5],
	0x70: [5, 9],
	0x76: [11, 15],
};

/** The formula with its strings in UTF-16 and other numbers for the rows that it names. Jumps
 * count bytes, themselves included, and grow with what they pass. */
export function widenVsdFormula(
	formula: Uint8Array,
	decode: (text: Uint8Array) => string,
	rowOf: (section: number, row: number) => number = (_, row) => row,
): Uint8Array {
	if (![STRING, LONG_STRING, ...Object.keys(ROW_AT).map(Number)].some((code) => formula.includes(code))) return formula;
	const view = new DataView(formula.buffer, formula.byteOffset, formula.byteLength);
	const parts: { at: number; end: number; bytes: Uint8Array; jump: boolean }[] = [];
	let at = 0;
	while (formula[at] !== END) {
		const code = formula[at];
		let end: number;
		let bytes: Uint8Array | undefined;
		if (code === STRING) {
			// A length byte, the characters and a zero.
			end = at + 3 + (formula[at + 1] ?? 0);
			const text = decode(formula.subarray(at + 2, end - 1));
			if (text.length > MAX_SHORT) throw new VsdError('unsupported-legacy-formula');
			bytes = new Uint8Array(4 + text.length * 2);
			bytes.set([STRING, text.length]);
			for (let i = 0; i < text.length; i++) {
				new DataView(bytes.buffer).setUint16(2 + i * 2, text.charCodeAt(i), true);
			}
		} else if (code === LONG_STRING) {
			if (at + 5 > formula.length) throw new VsdError('unsupported-legacy-formula');
			end = at + 6 + view.getUint32(at + 1, true);
			if (end > formula.length) throw new VsdError('unsupported-legacy-formula');
			const text = decode(formula.subarray(at + 5, end - 1));
			bytes = new Uint8Array(7 + text.length * 2);
			bytes[0] = LONG_STRING;
			new DataView(bytes.buffer).setUint32(1, text.length, true);
			for (let i = 0; i < text.length; i++) new DataView(bytes.buffer).setUint16(5 + i * 2, text.charCodeAt(i), true);
		} else if (code === 0x8a || code === 0x8b) {
			const head = at + (code === 0x8a ? 13 : 3);
			if (head + 4 > formula.length) throw new VsdError('unsupported-legacy-formula');
			end = head + 4 + view.getUint32(head, true) * (code === 0x8a ? 32 : 16);
		} else {
			const size = code === undefined ? undefined : operandSize(code);
			if (size === undefined) throw new VsdError('unsupported-legacy-formula');
			end = at + 1 + size;
		}
		if (end >= formula.length) throw new VsdError('unsupported-legacy-formula');
		const jump = code !== undefined && code >= 0xa0 && code <= 0xa3;
		bytes ??= new Uint8Array(formula.subarray(at, end));
		const place = code === undefined ? undefined : ROW_AT[code];
		if (place) {
			const [row, section] = place;
			new DataView(bytes.buffer).setUint32(row, rowOf(bytes[section]!, view.getUint32(at + row, true)), true);
		}
		parts.push({ at, end, bytes, jump });
		at = end;
	}
	for (const part of parts) {
		if (!part.jump) continue;
		const target = part.at + view.getUint32(part.at + 1, true);
		const passed = parts.filter((item) => item.at >= part.at && item.end <= target);
		const distance = passed.reduce((sum, item) => sum + item.bytes.length, 0);
		const inside = parts.find((item) => item.at < target && item.end > target);
		if (inside || target > at) throw new VsdError('unsupported-legacy-formula');
		new DataView(part.bytes.buffer).setUint32(1, distance, true);
	}
	const size = parts.reduce((sum, item) => sum + item.bytes.length, 0);
	const result = new Uint8Array(size + formula.length - at);
	let cursor = 0;
	for (const { bytes } of parts) {
		result.set(bytes, cursor);
		cursor += bytes.length;
	}
	result.set(formula.subarray(at), cursor);
	return result;
}
