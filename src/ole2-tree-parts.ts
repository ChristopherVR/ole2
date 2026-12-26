/**
 * Compound files written in parts: neither the file nor a stream has to fit in
 * one `Uint8Array`, so a version 4 file can grow past 2 GiB.
 *
 * @module ole2-tree-parts
 */
import { planCompoundFile, type CompoundFilePlan } from './ole2-tree-layout.js';
import type { CompoundFileBuildOptions, CompoundFileNode } from './ole2-tree-write.js';

/** The part of a web `ReadableStream` that is needed. Not every browser can iterate one. */
export interface CompoundFileReadableStream {
	getReader(): { read(): Promise<{ done: boolean; value?: Uint8Array }>; cancel?(): Promise<unknown> };
}
/** Content of a stream whose size is known before its bytes. */
export interface CompoundFileStreamSource {
	readonly size: number;
	/** Produces exactly `size` bytes, in parts of any length. Called once for each time the file is written. */
	parts(): Iterable<Uint8Array> | AsyncIterable<Uint8Array> | CompoundFileReadableStream;
}
export type CompoundFileStreamData = Uint8Array | CompoundFileStreamSource;
/** As `CompoundFileNode`, with streams that can also be given in parts. */
export interface CompoundFilePartsNode extends Omit<CompoundFileNode, 'data'> { data?: CompoundFileStreamData }

export interface CompoundFileParts {
	/** Length of the whole file. */
	readonly size: number;
	/** The file from start to end. A part can be a view of the data that was given, so do not change
	 * it. Throws when a source is asynchronous or does not produce the size it states. */
	parts(): Generator<Uint8Array, void, undefined>;
	/** The same for sources that are asynchronous, such as the stream of a `Blob`. */
	partsAsync(): AsyncGenerator<Uint8Array, void, undefined>;
}

/** Smaller pieces are gathered into parts of this size. */
const PART = 0x10000;

/** Turns pieces into parts, and leaves the range lock sector empty ([MS-CFB] 2.8). */
class PartWriter {
	#at = 0;
	#pending = new Uint8Array(PART);
	#used = 0;
	constructor(private readonly plan: CompoundFilePlan) {}
	*write(bytes: Uint8Array): Generator<Uint8Array, void, undefined> {
		const { rangeLock } = this.plan;
		if (rangeLock !== undefined && this.#at <= rangeLock && this.#at + bytes.length > rangeLock) {
			const before = rangeLock - this.#at;
			yield* this.#put(bytes.subarray(0, before));
			yield* this.#put(new Uint8Array(0x1000));
			bytes = bytes.subarray(before);
		}
		yield* this.#put(bytes);
	}
	*zeros(count: number): Generator<Uint8Array, void, undefined> {
		if (count) yield* this.write(new Uint8Array(count));
	}
	*finish(): Generator<Uint8Array, void, undefined> {
		if (this.#used) yield this.#pending.subarray(0, this.#used);
		if (this.#at !== this.plan.size) throw new Error('CFB layout does not match its content');
	}
	*#put(bytes: Uint8Array): Generator<Uint8Array, void, undefined> {
		if (!bytes.length) return;
		this.#at += bytes.length;
		if (this.#used && this.#used + bytes.length > PART) {
			yield this.#pending.subarray(0, this.#used);
			this.#pending = new Uint8Array(PART);
			this.#used = 0;
		}
		if (bytes.length >= PART / 2 && !this.#used) yield bytes;
		else { this.#pending.set(bytes, this.#used); this.#used += bytes.length; }
	}
}

/** Checks that a source keeps to its size, which the layout depends on. */
export function counter(size: number): { add(part: Uint8Array): Uint8Array; end(): void } {
	let seen = 0;
	const fail = (): never => { throw new Error(`CFB stream source does not produce the ${size} bytes it states`); };
	return {
		add(part) {
			if (!(part instanceof Uint8Array)) throw new TypeError('CFB stream sources produce Uint8Array parts');
			seen += part.length;
			return seen > size ? fail() : part;
		},
		end() { if (seen !== size) fail(); },
	};
}

export function* writeParts(plan: CompoundFilePlan): Generator<Uint8Array, void, undefined> {
	const writer = new PartWriter(plan);
	for (const piece of plan.pieces()) {
		if (typeof piece === 'number') yield* writer.zeros(piece);
		else if (piece instanceof Uint8Array) yield* writer.write(piece);
		else {
			const count = counter(piece.size), parts = piece.parts();
			if (!(Symbol.iterator in parts)) throw new TypeError('A CFB stream source is asynchronous; use partsAsync()');
			for (const part of parts) yield* writer.write(count.add(part));
			count.end();
		}
	}
	yield* writer.finish();
}

async function* readAll(stream: CompoundFileReadableStream): AsyncGenerator<Uint8Array, void, undefined> {
	const reader = stream.getReader();
	let done = false;
	try {
		for (;;) {
			const next = await reader.read();
			if (next.done) { done = true; return; }
			yield next.value!;
		}
	} finally {
		if (!done) await reader.cancel?.();
	}
}
export const iterate = (parts: ReturnType<CompoundFileStreamSource['parts']>) =>
	Symbol.iterator in parts || Symbol.asyncIterator in parts ? parts : readAll(parts);

async function* writePartsAsync(plan: CompoundFilePlan): AsyncGenerator<Uint8Array, void, undefined> {
	const writer = new PartWriter(plan);
	for (const piece of plan.pieces()) {
		if (typeof piece === 'number') yield* writer.zeros(piece);
		else if (piece instanceof Uint8Array) yield* writer.write(piece);
		else {
			const count = counter(piece.size);
			for await (const part of iterate(piece.parts())) yield* writer.write(count.add(part));
			count.end();
		}
	}
	yield* writer.finish();
}

/**
 * Lay out a compound file as `buildCompoundFile` does, and produce it in parts.
 * The layout is worked out and checked at once; the content is only read while
 * the parts are taken, and only the directory and small tables are held in memory.
 */
export function buildCompoundFileParts(nodes: readonly CompoundFilePartsNode[], options: CompoundFileBuildOptions = {}): CompoundFileParts {
	const plan = planCompoundFile(nodes, options);
	return { size: plan.size, parts: () => writeParts(plan), partsAsync: () => writePartsAsync(plan) };
}
