/**
 * The small ZIP packages that PowerPoint stores inside binary records (APPNOTE
 * 6.3): bounded reading, and writing that copies every entry it was not asked
 * to change byte for byte.
 *
 * @module ppt/ooxml/zip
 */

import { DocInflateError, inflateRaw } from '../../doc-inflate.js';
import { zlibCompress } from '../../utils/deflate.js';
import { crc32 } from '../../utils/png-encoder.js';
import { ByteWriter } from '../writer/byte-writer.js';

const LOCAL = 0x04034b50;
const CENTRAL = 0x02014b50;
const END = 0x06054b50;
const MAX_ENTRIES = 4096;
/** Unpacked bytes of one part, and of all parts read from one package. */
const MAX_PART = 64 * 1024 * 1024;

export class ZipError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'ZipError';
	}
}
const fail = (message: string): never => {
	throw new ZipError(message);
};

interface Entry {
	name: string;
	/** Central directory record as stored. */
	central: Uint8Array;
	/** Local header, data and descriptor as stored. */
	local: Uint8Array;
	data: Uint8Array;
	method: number;
	size: number;
	crc: number;
}

/** Parts of a package by name. Changes produce a new package. */
export class ZipPackage {
	readonly #entries: readonly Entry[];
	readonly #changes = new Map<string, Uint8Array | null>();
	#budget = MAX_PART;

	/** Without bytes the package starts empty. */
	constructor(bytes?: Uint8Array) {
		this.#entries = bytes ? readEntries(bytes) : [];
	}
	/** Part names in file order. */
	get names(): string[] {
		return [...this.#entries.map((entry) => entry.name).filter((name) => this.#changes.get(name) !== null), ...this.#added()];
	}
	#added(): string[] {
		return [...this.#changes].filter(([name, data]) => data && !this.#entries.some((entry) => entry.name === name)).map(([name]) => name);
	}
	has(name: string): boolean {
		return this.names.includes(name);
	}
	/** Unpacked bytes of a part, or undefined when there is none. */
	read(name: string): Uint8Array | undefined {
		const changed = this.#changes.get(name);
		if (changed !== undefined) return changed ?? undefined;
		const entry = this.#entries.find((item) => item.name === name);
		if (!entry) return undefined;
		if (entry.size > this.#budget) fail('Package part exceeds the processing limit');
		this.#budget -= entry.size;
		let data: Uint8Array;
		try {
			data = entry.method === 0 ? entry.data.slice() : inflateRaw(entry.data, 0, entry.size);
		} catch (error) {
			throw error instanceof DocInflateError ? new ZipError(error.message) : error;
		}
		if (data.length !== entry.size || crc32(data) !== entry.crc) fail('Package part is damaged');
		return data;
	}
	/** Replace or add a part; `null` removes it. */
	set(name: string, data: Uint8Array | null): void {
		this.#changes.set(name, data);
	}
	serialize(): Uint8Array {
		const out = new ByteWriter();
		const directory = new ByteWriter();
		let count = 0;
		const put = (local: Uint8Array, central: Uint8Array): void => {
			const record = central.slice();
			new DataView(record.buffer).setUint32(42, out.size, true);
			out.bytes(local);
			directory.bytes(record);
			count++;
		};
		for (const entry of this.#entries) {
			const change = this.#changes.get(entry.name);
			if (change === null) continue;
			if (change === undefined) put(entry.local, entry.central);
			else put(...pack(entry.name, change));
		}
		for (const name of this.#added()) put(...pack(name, this.#changes.get(name)!));
		if (count > MAX_ENTRIES) fail('Package has too many parts');
		const at = out.size;
		out.append(directory);
		return out.u32(END).u16(0).u16(0).u16(count).u16(count).u32(directory.size).u32(at).u16(0).toBytes();
	}
}

/** Local and central records of a new part, dated as PowerPoint dates them. */
function pack(name: string, data: Uint8Array): [Uint8Array, Uint8Array] {
	const packed = zlibCompress(data).slice(2, -4);
	const title = new TextEncoder().encode(name);
	const common = (w: ByteWriter): ByteWriter =>
		w.u16(20).u16(0).u16(8).u16(0).u16(0x21).u32(crc32(data)).u32(packed.length).u32(data.length).u16(title.length).u16(0);
	const local = common(new ByteWriter().u32(LOCAL)).bytes(title).bytes(packed).toBytes();
	const central = common(new ByteWriter().u32(CENTRAL).u16(20)).u16(0).u16(0).u16(0).u32(0).u32(0).bytes(title).toBytes();
	return [local, central];
}

function readEntries(bytes: Uint8Array): Entry[] {
	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	let end = bytes.length - 22;
	// The archive comment that may follow the end record has at most 65535 bytes.
	for (const least = Math.max(0, end - 0xffff); end >= least; end--) if (view.getUint32(end, true) === END) break;
	if (end < 0 || view.getUint32(end, true) !== END) fail('Not a ZIP package');
	const count = view.getUint16(end + 10, true);
	let at = view.getUint32(end + 16, true);
	if (view.getUint16(end + 4, true) || view.getUint16(end + 8, true) !== count || count > MAX_ENTRIES || at > end) fail('Unsupported ZIP package');
	const entries: Entry[] = [];
	const names = new Set<string>();
	const spans: Array<[number, number]> = [];
	for (let i = 0; i < count; i++) {
		if (at + 46 > end || view.getUint32(at, true) !== CENTRAL) fail('Damaged ZIP directory');
		const [flags, method, crc, packed, size] = [view.getUint16(at + 8, true), view.getUint16(at + 10, true), view.getUint32(at + 16, true), view.getUint32(at + 20, true), view.getUint32(at + 24, true)];
		const [nameSize, extra, comment, start] = [view.getUint16(at + 28, true), view.getUint16(at + 30, true), view.getUint16(at + 32, true), view.getUint32(at + 42, true)];
		const next = at + 46 + nameSize + extra + comment;
		if (next > end || flags & 0x2041 || (method !== 0 && method !== 8)) fail('Unsupported ZIP entry');
		const name = new TextDecoder().decode(bytes.subarray(at + 46, at + 46 + nameSize));
		if (names.has(name)) fail('ZIP package has duplicate parts');
		names.add(name);
		if (start + 30 > bytes.length || view.getUint32(start, true) !== LOCAL) fail('Damaged ZIP entry');
		const data = start + 30 + view.getUint16(start + 26, true) + view.getUint16(start + 28, true);
		let stop = data + packed;
		if (stop > bytes.length || (method === 0 && packed !== size)) fail('Damaged ZIP entry');
		const body = bytes.subarray(data, stop);
		// A data descriptor follows entries that were written as a stream.
		if (flags & 8) stop += stop + 4 <= bytes.length && view.getUint32(stop, true) === 0x08074b50 ? 16 : 12;
		if (stop > bytes.length) fail('Damaged ZIP entry');
		spans.push([start, stop]);
		entries.push({ name, central: bytes.subarray(at, next), local: bytes.subarray(start, stop), data: body, method, size, crc });
		at = next;
	}
	spans.sort((a, b) => a[0] - b[0]);
	if (spans.some(([start], i) => i > 0 && start < spans[i - 1]![1])) fail('ZIP entries overlap');
	return entries;
}
