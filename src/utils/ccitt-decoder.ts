/**
 * Decodes fax-compressed bitmaps (ITU-T T.4 and T.6), as TIFF stores them.
 *
 * @module utils/ccitt-decoder
 */

/** Codes of the runs 0 to 63, then of 64, 128, ... 1728. */
const WHITE =
	'00110101 000111 0111 1000 1011 1100 1110 1111 10011 10100 00111 01000 001000 000011 110100 110101 101010 101011 0100111 0001100 0001000 0010111 0000011 0000100 0101000 0101011 0010011 0100100 0011000 00000010 00000011 00011010 00011011 00010010 00010011 00010100 00010101 00010110 00010111 00101000 00101001 00101010 00101011 00101100 00101101 00000100 00000101 00001010 00001011 01010010 01010011 01010100 01010101 00100100 00100101 01011000 01011001 01011010 01011011 01001010 01001011 00110010 00110011 00110100 11011 10010 010111 0110111 00110110 00110111 01100100 01100101 01101000 01100111 011001100 011001101 011010010 011010011 011010100 011010101 011010110 011010111 011011000 011011001 011011010 011011011 010011000 010011001 010011010 011000 010011011';
const BLACK =
	'0000110111 010 11 10 011 0011 0010 00011 000101 000100 0000100 0000101 0000111 00000100 00000111 000011000 0000010111 0000011000 0000001000 00001100111 00001101000 00001101100 00000110111 00000101000 00000010111 00000011000 000011001010 000011001011 000011001100 000011001101 000001101000 000001101001 000001101010 000001101011 000011010010 000011010011 000011010100 000011010101 000011010110 000011010111 000001101100 000001101101 000011011010 000011011011 000001010100 000001010101 000001010110 000001010111 000001100100 000001100101 000001010010 000001010011 000000100100 000000110111 000000111000 000000100111 000000101000 000001011000 000001011001 000000101011 000000101100 000001011010 000001100110 000001100111 0000001111 000011001000 000011001001 000001011011 000000110011 000000110100 000000110101 0000001101100 0000001101101 0000001001010 0000001001011 0000001001100 0000001001101 0000001110010 0000001110011 0000001110100 0000001110101 0000001110110 0000001110111 0000001010010 0000001010011 0000001010100 0000001010101 0000001011010 0000001011011 0000001100100 0000001100101';
/** Codes of 1792, 1856, ... 2560 for both colours. */
const LONG =
	'00000001000 00000001100 00000001101 000000010010 000000010011 000000010100 000000010101 000000010110 000000010111 000000011100 000000011101 000000011110 000000011111';
/** Codes of the two-dimensional modes. */
const MODES = { '0001': 'pass', '001': 'horizontal', '1': 0, '011': 1, '000011': 2, '0000011': 3, '010': -1, '000010': -2, '0000010': -3 } as const;
type Mode = (typeof MODES)[keyof typeof MODES];

/** Lookup keys: the code with a leading 1, so that leading zeros count. */
const key = (code: string): number => parseInt(`1${code}`, 2);
const runTable = (codes: string): ReadonlyMap<number, number> =>
	new Map([
		...codes.split(' ').map((code, i): [number, number] => [key(code), i < 64 ? i : (i - 63) * 64]),
		...LONG.split(' ').map((code, i): [number, number] => [key(code), 1792 + i * 64]),
	]);
const RUNS = [runTable(WHITE), runTable(BLACK)] as const;
const MODE_TABLE: ReadonlyMap<number, Mode> = new Map(Object.entries(MODES).map(([code, mode]) => [key(code), mode]));

class CcittError extends Error {}

class BitReader {
	at = 0;
	constructor(readonly bytes: Uint8Array) {}
	get left(): number {
		return this.bytes.length * 8 - this.at;
	}
	bit(): number {
		if (this.left <= 0) throw new CcittError();
		const bit = (this.bytes[this.at >> 3]! >> (7 - (this.at & 7))) & 1;
		this.at++;
		return bit;
	}
	code<T>(table: ReadonlyMap<number, T>): T {
		for (let code = 1, length = 0; length < 13; length++) {
			code = (code << 1) | this.bit();
			const found = table.get(code);
			if (found !== undefined) return found;
		}
		throw new CcittError();
	}
	run(color: number): number {
		let total = 0;
		for (;;) {
			const run = this.code(RUNS[color]!);
			total += run;
			if (run < 64) return total;
			if (total > 0xffff) throw new CcittError();
		}
	}
	/** Skip an end-of-line code with its fill bits; false when none follows. */
	endOfLine(): boolean {
		const start = this.at;
		let zeros = 0;
		while (this.left > 0) {
			if (!this.bit()) zeros++;
			else if (zeros >= 11) return true;
			else break;
		}
		this.at = start;
		return false;
	}
}

export interface CcittOptions {
	readonly width: number;
	readonly rows: number;
	/** `rle` is TIFF's modified Huffman form, `t4` group 3 and `t6` group 4. */
	readonly coding: 'rle' | 't4' | 't6';
	/** Group 3 rows with a tag bit that tells how each one is coded. */
	readonly twoDimensional?: boolean;
}

/**
 * Colour changes of one row, coded against the row above. Even entries start
 * black runs and odd ones white runs.
 */
function changesFrom(bits: BitReader, above: readonly number[], width: number): number[] {
	const changes: number[] = [];
	let at = 0, color = 0, start = true;
	/** First change above to the right of `at` and of the opposite colour. */
	const reference = (): number => {
		let i = color;
		while (i < above.length && (start ? above[i]! < at : above[i]! <= at)) i += 2;
		return i;
	};
	while (at < width) {
		const mode = bits.code(MODE_TABLE), b1 = reference();
		if (mode === 'pass') {
			at = above[b1 + 1] ?? width;
			start = false;
			continue;
		}
		if (mode === 'horizontal') {
			const first = at + bits.run(color), second = first + bits.run(color ^ 1);
			if (second > width) throw new CcittError();
			changes.push(first, second);
			at = second;
		} else {
			const next = (above[b1] ?? width) + mode;
			if (next < at || next > width) throw new CcittError();
			changes.push(next);
			at = next;
			color ^= 1;
		}
		start = false;
	}
	return changes;
}

/** Runs of no length are not colour changes. */
function withoutEmptyRuns(changes: readonly number[]): number[] {
	const out: number[] = [];
	for (const change of changes) {
		if (out.length && out[out.length - 1] === change) out.pop();
		else out.push(change);
	}
	return out;
}

function changesOf(bits: BitReader, width: number): number[] {
	const changes: number[] = [];
	for (let at = 0, color = 0; at < width; color ^= 1) {
		at += bits.run(color);
		if (at > width) throw new CcittError();
		changes.push(at);
	}
	return changes;
}

/** One byte for each pixel, 1 for black; undefined when the data is damaged. */
export function decodeCcitt(data: Uint8Array, { width, rows, coding, twoDimensional = false }: CcittOptions): Uint8Array | undefined {
	const bits = new BitReader(data), out = new Uint8Array(width * rows);
	let above: number[] = [];
	try {
		for (let y = 0; y < rows; y++) {
			let changes: number[];
			if (coding === 't6') changes = changesFrom(bits, above, width);
			else {
				if (coding === 'rle') bits.at = (bits.at + 7) & ~7;
				else bits.endOfLine();
				changes = coding === 't4' && twoDimensional && !bits.bit() ? changesFrom(bits, above, width) : changesOf(bits, width);
			}
			for (let i = 0; i < changes.length; i += 2) out.fill(1, y * width + changes[i]!, y * width + (changes[i + 1] ?? width));
			above = withoutEmptyRuns(changes);
		}
	} catch (error) {
		if (error instanceof CcittError) return undefined;
		throw error;
	}
	return out;
}
