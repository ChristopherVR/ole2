/**
 * Text of Excel 5.0/95 workbooks: bytes of one code page for the whole file.
 *
 * @module legacy-excel-biff5-text
 */
import { refuse } from './legacy-excel-stream-model.js';
import { biff5TextDecoder } from './legacy-excel-biff5-records.js';

/** Code pages with one byte for each character. */
const SINGLE = new Set([866, 874, 1250, 1251, 1252, 1253, 1254, 1255, 1256, 1257, 1258]);
/** East Asian code pages with one or two bytes for each character. */
const DOUBLE = new Set([932, 936, 949, 950]);
const UNKNOWN = 0x3f;

export class Biff5TextEncoder {
	readonly #bytes = new Map<string, number>();
	/** Characters that the code page does not have; they became question marks. */
	missing = 0;
	/** Sheets that got another name, because the code page does not have theirs. */
	readonly renamed = new Map<string, string>();

	constructor(readonly codePage: number) {
		if (!SINGLE.has(codePage) && !DOUBLE.has(codePage)) refuse('code-page-not-supported');
		const decoder = biff5TextDecoder(codePage);
		const add = (text: string, value: number): void => {
			if (text.length === 1 && text !== '\ufffd' && !this.#bytes.has(text)) this.#bytes.set(text, value);
		};
		for (let byte = 0; byte < 0x100; byte++) {
			// Control characters stand for themselves, also where a page leaves them open.
			if (byte < 0x80) this.#bytes.set(String.fromCharCode(byte), byte);
			else add(decoder.decode(Uint8Array.of(byte)), byte);
		}
		if (!DOUBLE.has(codePage)) return;
		for (let lead = 0x81; lead < 0xff; lead++)
			for (let trail = 0x40; trail < 0xff; trail++) add(decoder.decode(Uint8Array.of(lead, trail)), (lead << 8) | trail);
	}

	/** Whether the last text was longer than its limit. */
	cut = false;

	/** Bytes of a text, cut after the last character that fits in `limit` bytes. */
	encode(text: string, limit = Infinity): Uint8Array {
		const out: number[] = [];
		this.cut = false;
		for (const character of text) {
			const value = this.#bytes.get(character);
			const bytes = this.#value(character, value);
			if (out.length + bytes.length > limit) {
				this.cut = true;
				break;
			}
			if (value === undefined) this.missing++;
			out.push(...bytes);
		}
		return Uint8Array.from(out);
	}

	/** Number of bytes of a text. */
	measure(text: string): number {
		let size = 0;
		for (const character of text) size += this.#value(character, this.#bytes.get(character)).length;
		return size;
	}

	/** Whether every character of a text exists in the code page. */
	has(text: string): boolean {
		return [...text].every((character) => this.#bytes.has(character));
	}

	#value(character: string, value: number | undefined): number[] {
		if (value === undefined) return new Array<number>(character.length).fill(UNKNOWN);
		return value > 0xff ? [value >> 8, value & 0xff] : [value];
	}
}
