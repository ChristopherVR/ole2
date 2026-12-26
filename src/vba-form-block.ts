/**
 * Property blocks of [MS-OFORMS] 2.1.1: a mask of the values that differ
 * from their defaults, the short values, and then the long ones.
 *
 * @module vba-form-block
 */

import { ByteWriter } from './ppt/writer/byte-writer.js';
import { VbaError } from './vba-limits.js';

/** Bytes a value takes. `text` and `texts` keep their length among the short values; a `flag` has only its bit. */
export type FormFieldKind = 1 | 2 | 4 | 'text' | 'texts' | 'pair' | 'flag';
export type FormField = readonly [name: string, bit: number, kind: FormFieldKind];
export type FormPair = readonly [number, number];
export type FormValue = number | string | readonly string[] | FormPair;
export type FormValues = Map<string, FormValue>;

const COMPRESSED = 0x80000000;

export const malformed = (what: string): never => {
	throw new VbaError('malformed-form', `The form has ${what}`);
};

/** Bounded reader of a form stream. */
export class FormReader {
	readonly #view: DataView;
	#at = 0;
	constructor(readonly bytes: Uint8Array) {
		this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	}
	get at(): number {
		return this.#at;
	}
	get left(): number {
		return this.bytes.length - this.#at;
	}
	take(size: number): Uint8Array {
		if (size > this.left) malformed('a stream that ends too soon');
		this.#at += size;
		return this.bytes.subarray(this.#at - size, this.#at);
	}
	number(size: 1 | 2 | 4): number {
		const at = this.#at;
		this.take(size);
		return size === 4 ? this.#view.getUint32(at, true) : size === 2 ? this.#view.getUint16(at, true) : this.bytes[at]!;
	}
	align(size: number): void {
		this.take(-this.#at & (size - 1));
	}
	text(length: number): string {
		const wide = length < COMPRESSED;
		const data = this.take(length % COMPRESSED);
		let text = '';
		for (let i = 0; i + (wide ? 1 : 0) < data.length; i += wide ? 2 : 1) text += String.fromCharCode(wide ? data[i]! | (data[i + 1]! << 8) : data[i]!);
		return text;
	}
}

/** Read a block with its header: a version and the size of what follows. */
export function readBlock(stream: FormReader, fields: readonly FormField[], version = 0x0200): FormValues {
	if (stream.number(2) !== version) malformed('a block of an unknown version');
	const size = stream.number(2);
	if (size < 4) malformed('a block that is too short');
	const block = new FormReader(stream.take(size));
	const mask = block.number(4);
	const present = fields.filter(([, bit]) => (mask >>> bit) & 1);
	if (present.reduce((sum, [, bit]) => sum + 2 ** bit, 0) !== mask) malformed('values of an unknown kind');
	const values: FormValues = new Map();
	for (const [name, , kind] of present) {
		if (kind === 'flag' || kind === 'pair') continue;
		const bytes = typeof kind === 'number' ? kind : 4;
		block.align(bytes);
		values.set(name, block.number(bytes));
	}
	block.align(4);
	for (const [name, , kind] of present) {
		if (kind === 'flag') values.set(name, 1);
		else if (kind === 'pair') values.set(name, [block.number(4) | 0, block.number(4) | 0]);
		else if (kind === 'text') {
			values.set(name, block.text(values.get(name) as number));
			if (block.left) block.align(4);
		} else if (kind === 'texts') {
			const list = new FormReader(block.take(values.get(name) as number));
			const texts: string[] = [];
			while (list.left) {
				texts.push(list.text(list.number(4)));
				if (list.left) list.align(4);
			}
			values.set(name, texts);
		}
	}
	return values;
}

const pad = (w: ByteWriter, size: number): void => {
	while (w.size % size) w.u8(0);
};
function writeText(w: ByteWriter, text: string): number {
	const wide = /[^\u0000-\u00ff]/u.test(text);
	const start = w.size;
	if (wide) w.utf16(text);
	else w.bytes(Uint8Array.from(text, (char) => char.charCodeAt(0)));
	const length = w.size - start;
	pad(w, 4);
	return wide ? length : COMPRESSED + length;
}

export function writeBlock(values: FormValues, fields: readonly FormField[], version = 0x0200): Uint8Array {
	const short = new ByteWriter();
	const long = new ByteWriter();
	let mask = 0;
	for (const [name, bit, kind] of fields) {
		const value = values.get(name);
		if (value === undefined) continue;
		mask = (mask | (1 << bit)) >>> 0;
		if (kind === 'flag') continue;
		if (kind === 'pair') {
			const [first, second] = value as FormPair;
			long.i32(first).i32(second);
			continue;
		}
		pad(short, typeof kind === 'number' ? kind : 4);
		if (kind === 1) short.u8(value as number);
		else if (kind === 2) short.u16((value as number) & 0xffff);
		else if (kind === 4) short.u32((value as number) >>> 0);
		else if (kind === 'text') short.u32(writeText(long, value as string));
		else {
			const list = new ByteWriter();
			for (const text of value as readonly string[]) {
				const body = new ByteWriter();
				const length = writeText(body, text);
				list.u32(length).bytes(body.toBytes());
			}
			short.u32(list.size);
			long.bytes(list.toBytes());
		}
	}
	pad(short, 4);
	const size = 4 + short.size + long.size;
	if (size > 0xffff) throw new VbaError('invalid-form', 'A control of the form holds too much text');
	return new ByteWriter().u16(version).u16(size).u32(mask).bytes(short.toBytes()).bytes(long.toBytes()).toBytes();
}
