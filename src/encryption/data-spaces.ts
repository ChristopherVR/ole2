/**
 * Data spaces: which streams of a compound file were transformed, and how
 * ([MS-OFFCRYPTO] 2.1). Office uses them for encryption and rights management.
 *
 * @module encryption/data-spaces
 */
import { Ole2PasswordError } from '../ole2-document-error.js';
import { parseOle2 } from '../ole2-parser-read.js';
import { ENTRY_TYPE_STREAM } from '../ole2-parser-types.js';

/** A transform of a data space. */
export interface OfficeTransform {
	readonly name: string;
	/** Identifier of the transform, as stored: `{C73DFACD-061F-43B0-8B64-0C620D2A8B50}` for rights management. */
	readonly id: string;
	readonly className: string;
	/** What follows the header of the transform. */
	readonly data: Uint8Array;
	/** Names of the other streams that the transform keeps, such as licences. */
	readonly streams: readonly string[];
}
export interface OfficeDataSpace {
	readonly name: string;
	/** Paths of the streams and storages the transforms apply to, in the order of writing. */
	readonly content: readonly (readonly string[])[];
	readonly transforms: readonly OfficeTransform[];
}

export const DATA_SPACES = '\x06DataSpaces';
const MAX_ITEMS = 1024;

/** Reads length-prefixed items; throws RangeError past the end. */
export class ItemReader {
	at = 0;
	readonly #view: DataView;
	constructor(readonly bytes: Uint8Array) { this.#view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
	u32(): number { const value = this.#view.getUint32(this.at, true); this.at += 4; return value; }
	take(size: number): Uint8Array {
		if (size > this.bytes.length - this.at) throw new RangeError('Truncated');
		const value = this.bytes.subarray(this.at, this.at + size);
		// The padding of the last item can be missing.
		this.at = Math.min(this.bytes.length, this.at + size + (-size & 3));
		return value;
	}
	utf16(): string { return new TextDecoder('utf-16le').decode(this.take(this.u32())); }
	utf8(): string { return new TextDecoder().decode(this.take(this.u32())); }
	count(): number { const value = this.u32(); if (value > MAX_ITEMS) throw new RangeError('Too many items'); return value; }
}

/** The data spaces of a compound file; undefined when it has none. Throws `Ole2PasswordError` when they are damaged. */
export function readOfficeDataSpaces(input: Uint8Array): readonly OfficeDataSpace[] | undefined {
	const file = parseOle2(input), stream = (...path: string[]): Uint8Array | undefined => {
		const entry = file.findEntry([DATA_SPACES, ...path]);
		return entry?.type === ENTRY_TYPE_STREAM ? file.getStreamById(entry.id) : undefined;
	};
	const map = stream('DataSpaceMap');
	if (!map) return undefined;
	try {
		const reader = new ItemReader(map), header = reader.u32(), count = reader.count(), spaces: OfficeDataSpace[] = [];
		reader.at = header;
		for (let i = 0; i < count; i++) {
			const start = reader.at, length = reader.u32(), path = Array.from({ length: reader.count() }, () => { reader.u32(); return reader.utf16(); }), name = reader.utf16();
			reader.at = start + length;
			if (length < 8 || reader.at > map.length) throw new RangeError('Truncated');
			const known = spaces.find((space) => space.name === name);
			if (known) { (known.content as (readonly string[])[]).push(path); continue; }
			const definition = stream('DataSpaceInfo', name);
			if (!definition) throw new RangeError('Missing definition');
			const list = new ItemReader(definition), from = list.u32(), names = list.count();
			list.at = from;
			spaces.push({ name, content: [path], transforms: Array.from({ length: names }, () => {
				const transform = list.utf16(), primary = stream('TransformInfo', transform, '\x06Primary');
				if (!primary) throw new RangeError('Missing transform');
				const info = new ItemReader(primary), end = info.u32();
				info.u32();
				const id = info.utf16();
				info.at = end;
				const className = info.utf16(), data = new Uint8Array(primary.subarray(info.at + 12)), storage = file.findEntry([DATA_SPACES, 'TransformInfo', transform])!;
				return { name: transform, id, className, data, streams: file.entries.filter((entry) => entry.parentId === storage.id && entry.type === ENTRY_TYPE_STREAM && entry.name !== '\x06Primary').map((entry) => entry.name) };
			}) });
		}
		return spaces;
	} catch (error) {
		if (error instanceof RangeError) throw new Ole2PasswordError('unsupported-encryption', 'The data spaces of the file are damaged.');
		throw error;
	}
}
