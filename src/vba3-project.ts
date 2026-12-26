/**
 * The macro project of an Excel 5.0/95 workbook: the storage `_VBA_PROJECT`
 * with a stream `dir` and one stream for each module. No specification covers
 * it. The layout was worked out from workbooks that Excel 97 to 2003 saved for
 * both formats, which hold the same macros a second time as text.
 *
 * This module reads `dir`: references, code page, the modules, and the names
 * that the code refers to by number.
 *
 * @module vba3-project
 */

import { decodeVbaText } from './vba-codepage.js';
import { VbaError, type VbaLimits } from './vba-limits.js';

export const malformedVba3 = (what: string): never => {
	throw new VbaError('malformed-project', `The Excel 5.0/95 macro project has ${what}`);
};

/** Bounded little-endian reader. */
export class Vba3Reader {
	readonly #view: DataView;
	constructor(readonly bytes: Uint8Array, public at = 0) {
		this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	}
	#check(at: number, size: number): number {
		if (at < 0 || size < 0 || at + size > this.bytes.length) malformedVba3('a stream that ends too soon');
		return at;
	}
	peek8(at: number): number { return this.#view.getUint8(this.#check(at, 1)); }
	peek16(at: number): number { return this.#view.getUint16(this.#check(at, 2), true); }
	peek32(at: number): number { return this.#view.getUint32(this.#check(at, 4), true); }
	u16(): number { const value = this.peek16(this.at); this.at += 2; return value; }
	u32(): number { const value = this.peek32(this.at); this.at += 4; return value; }
	take(size: number): Uint8Array {
		const at = this.#check(this.at, size);
		this.at += size;
		return this.bytes.subarray(at, at + size);
	}
	/** A block behind `FF FF 01 01` and its size. The first word differs in a few streams. */
	block(): Uint8Array {
		this.u16();
		if (this.u16() !== 0x0101) malformedVba3('no block where one belongs');
		return this.take(this.u32());
	}
}

/** Bytes up to the first zero from `at`. */
export function vba3String(bytes: Uint8Array, at: number): Uint8Array {
	if (at >= bytes.length) malformedVba3('a name outside its table');
	const end = bytes.indexOf(0, at);
	return bytes.subarray(at, end < 0 ? bytes.length : end);
}

export interface Vba3Module {
	readonly stream: string;
	readonly name: string;
}

export interface Vba3Directory {
	readonly codePage: number;
	readonly lcid: number;
	readonly description: string;
	readonly references: readonly string[];
	readonly modules: readonly Vba3Module[];
	/** The name for a number in the code. */
	name(id: number): string;
}

const SIGNATURE = 0x61cc;
const PROJECT_SIGNATURE = 0x51cc;
const NONE = 0xffff;
const HASH_BYTES = 64;
/** Bytes of a name in its table, and where it says where the characters are. */
const NAME_ENTRY = 10;
const NAME_AT = 6;

export function readVba3Directory(bytes: Uint8Array, limits: VbaLimits): Vba3Directory {
	const stream = new Vba3Reader(bytes);
	if (stream.u16() !== SIGNATURE) malformedVba3('an unknown directory');
	stream.take(8);
	const referenceCount = stream.u16();
	if (referenceCount > limits.maxReferences) throw new VbaError('limit-exceeded', 'The macro project exceeds maxReferences');
	stream.u16();
	const referenceBytes = Array.from({ length: referenceCount }, () => {
		const reference = stream.take(stream.u16());
		// Another workbook has its place a second time, relative to this one.
		if (reference[0] === 0x2a && reference[1] === 0x5c && reference[2] !== 0x47) stream.take(stream.u16());
		stream.take(6);
		return reference;
	});
	stream.take(stream.u16() * 4);
	if (stream.u16() !== PROJECT_SIGNATURE) malformedVba3('no description where it belongs');
	stream.take(4);
	const [, description] = Array.from({ length: 3 }, () => {
		const size = stream.u16();
		return size === NONE ? new Uint8Array() : stream.take(size);
	});
	stream.take(6);
	const lcid = stream.u32();
	stream.take(4);
	const codePage = stream.u16();
	stream.take(6 + HASH_BYTES);
	const text = (data: Uint8Array): string => decodeVbaText(data, codePage);

	const count = stream.u16();
	if (count > limits.maxModules) throw new VbaError('limit-exceeded', 'The macro project exceeds maxModules');
	const found = Array.from({ length: count }, () => {
		const name = text(stream.take(stream.u16()));
		stream.take(stream.u16());
		stream.take(5);
		const id = stream.u16();
		stream.take(10);
		return { stream: name, id };
	});
	stream.block();
	stream.take(6);
	const entries = new Vba3Reader(stream.take(stream.u32()));
	stream.take(4);
	const names = stream.take(stream.u32());
	const name = (id: number): string => {
		if (id + NAME_ENTRY > entries.bytes.length) malformedVba3('code with an unknown name');
		return text(vba3String(names, entries.peek16(id + NAME_AT)));
	};
	return {
		codePage, lcid, name,
		description: text(description!),
		references: referenceBytes.map(text),
		modules: found.map(({ stream: at, id }) => ({ stream: at, name: name(id) })),
	};
}
