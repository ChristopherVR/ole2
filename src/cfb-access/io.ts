/**
 * Random access to a file that does not have to fit in memory. The code that
 * reads and edits a compound file is written once, as steps that ask for reads
 * and writes; a driver answers them at once or waits for the answer.
 *
 * @module cfb-access/io
 */

/** Bytes that can be read at any position: a file, a database field, a server that answers range requests. */
export interface CompoundFileSource {
	/** Length of the file. */
	readonly size: number;
	/** Exactly `length` bytes from `offset` on. Never asked for bytes past `size`. The result is not changed or kept. */
	read(offset: number, length: number): Uint8Array | Promise<Uint8Array>;
}
/** A source that can be edited. */
export interface CompoundFileTarget extends CompoundFileSource {
	/** Store bytes at `offset`. Writing at or past the end makes the file longer. The bytes must not be kept: copy what is stored later. */
	write(offset: number, bytes: Uint8Array): void | Promise<void>;
	/** Cut the file. Used to take back what a failed edit has added; without it those bytes stay behind the end of the content. */
	truncate?(size: number): void | Promise<void>;
	/** Called when an edit is complete. */
	flush?(): void | Promise<void>;
}
/** The part of a `Blob` or `File` that is needed. */
export interface CompoundFileBlob {
	readonly size: number;
	slice(start: number, end: number): { arrayBuffer(): Promise<ArrayBuffer> };
}
/** The part of a `FileHandle` of Node.js, Bun and Deno (`node:fs/promises`) that is needed. */
export interface CompoundFileHandle {
	read(buffer: Uint8Array, offset: number, length: number, position: number): Promise<{ readonly bytesRead: number }>;
	write(buffer: Uint8Array, offset: number, length: number, position: number): Promise<{ readonly bytesWritten: number }>;
	stat(): Promise<{ readonly size: number }>;
	truncate(size: number): Promise<void>;
}
/** The part of a browser's `FileSystemSyncAccessHandle` that is needed. */
export interface CompoundFileSyncHandle {
	getSize(): number;
	read(buffer: Uint8Array, options: { at: number }): number;
	write(buffer: Uint8Array, options: { at: number }): number;
	truncate(size: number): void;
	flush(): void;
}
export type CompoundFileInput = Uint8Array | ArrayBuffer | CompoundFileBlob | CompoundFileHandle | CompoundFileSyncHandle | CompoundFileSource | CompoundFileTarget;

export class CompoundFileIoError extends Error {
	constructor(message: string, options?: { readonly cause?: unknown }) { super(message, options as ErrorOptions); this.name = 'CompoundFileIoError'; }
}

/** A file in memory that grows by itself. */
export class MemoryFile implements Backing {
	#bytes: Uint8Array;
	size: number;
	/** Takes a copy. */
	constructor(bytes: Uint8Array) { this.#bytes = new Uint8Array(bytes); this.size = bytes.length; }
	read(offset: number, length: number): Uint8Array { return this.#bytes.subarray(offset, offset + length); }
	write(offset: number, bytes: Uint8Array): void {
		const end = offset + bytes.length;
		if (end > this.#bytes.length) {
			const grown = new Uint8Array(Math.max(end, Math.min(this.#bytes.length * 2, this.#bytes.length + 0x4000000)));
			grown.set(this.#bytes.subarray(0, this.size));
			this.#bytes = grown;
		}
		this.#bytes.set(bytes, offset);
		this.size = Math.max(this.size, end);
	}
	truncate(size: number): void { this.#bytes.fill(0, size, this.size); this.size = size; }
	bytes(): Uint8Array { return this.#bytes.length === this.size ? this.#bytes : this.#bytes.slice(0, this.size); }
}

function handleFile(handle: CompoundFileHandle, size: number): Backing {
	return {
		size,
		async read(offset, length) {
			const bytes = new Uint8Array(length);
			for (let at = 0; at < length;) {
				const { bytesRead } = await handle.read(bytes, at, length - at, offset + at);
				if (!bytesRead) throw new CompoundFileIoError(`The file ends before byte ${offset + length}`);
				at += bytesRead;
			}
			return bytes;
		},
		async write(offset, bytes) {
			for (let at = 0; at < bytes.length;) {
				const { bytesWritten } = await handle.write(bytes, at, bytes.length - at, offset + at);
				if (!bytesWritten) throw new CompoundFileIoError(`Nothing was written at byte ${offset + at}`);
				at += bytesWritten;
			}
		},
		truncate: (length) => handle.truncate(length),
	};
}
function syncFile(handle: CompoundFileSyncHandle): Backing {
	return {
		size: handle.getSize(),
		read(offset, length) {
			const bytes = new Uint8Array(length);
			if (handle.read(bytes, { at: offset }) !== length) throw new CompoundFileIoError(`The file ends before byte ${offset + length}`);
			return bytes;
		},
		write(offset, bytes) { if (handle.write(bytes, { at: offset }) !== bytes.length) throw new CompoundFileIoError(`Not everything was written at byte ${offset}`); },
		truncate: (length) => handle.truncate(length),
		flush: () => handle.flush(),
	};
}

/** The form in which the code of this folder uses a file; `size` follows what is written. */
export interface Backing extends CompoundFileSource, Partial<Pick<CompoundFileTarget, 'write' | 'truncate' | 'flush'>> { size: number }

/** Bring every kind of input into one form. An array is only read, never changed. */
export async function sourceOf(input: CompoundFileInput): Promise<Backing> {
	const has = (name: string): boolean => typeof (input as unknown as Record<string, unknown>)[name] === 'function';
	if (input instanceof ArrayBuffer) input = new Uint8Array(input);
	if (input instanceof Uint8Array) {
		const bytes = input;
		return { size: bytes.length, read: (offset, length) => bytes.subarray(offset, offset + length) };
	}
	if (has('getSize')) return syncFile(input as CompoundFileSyncHandle);
	if (has('stat') && has('read')) return handleFile(input as CompoundFileHandle, (await (input as CompoundFileHandle).stat()).size);
	if (has('slice')) {
		const blob = input as CompoundFileBlob;
		return { size: blob.size, read: async (offset, length) => new Uint8Array(await blob.slice(offset, offset + length).arrayBuffer()) };
	}
	if (has('read') && Number.isSafeInteger((input as CompoundFileSource).size)) {
		const file = input as CompoundFileTarget;
		return {
			size: file.size, read: (offset, length) => file.read(offset, length),
			...(has('write') ? { write: (offset: number, bytes: Uint8Array) => file.write(offset, bytes) } : {}),
			...(has('truncate') ? { truncate: (size: number) => file.truncate!(size) } : {}),
			...(has('flush') ? { flush: () => file.flush!() } : {}),
		};
	}
	throw new TypeError('A compound file is read from bytes, a Blob, a file handle or an object with size and read()');
}

/** What a step asks for: something that may be a promise. */
export type Step<T> = Generator<() => unknown, T, unknown>;

/** Read, and check that the source keeps to its word. */
export function* readAt(source: CompoundFileSource, offset: number, length: number): Step<Uint8Array> {
	if (!length) return new Uint8Array(0);
	if (offset < 0 || offset + length > source.size) throw new CompoundFileIoError(`Read past the end of the file at ${offset}`);
	const bytes = (yield () => source.read(offset, length)) as Uint8Array;
	if (!(bytes instanceof Uint8Array) || bytes.length !== length) throw new CompoundFileIoError(`The source did not give the ${length} bytes at ${offset}`);
	return bytes;
}

export function* writeAt(file: Backing, offset: number, bytes: Uint8Array): Step<void> {
	if (!bytes.length) return;
	if (!file.write) throw new CompoundFileIoError('This file can only be read');
	yield () => file.write!(offset, bytes);
	file.size = Math.max(file.size, offset + bytes.length);
}

const isPromise = (value: unknown): value is PromiseLike<unknown> => typeof (value as { then?: unknown } | undefined)?.then === 'function';

export function runSync<T>(step: Step<T>): T {
	for (let next = step.next(); ;) {
		if (next.done) return next.value;
		let value: unknown;
		try {
			value = next.value();
			if (isPromise(value)) throw new TypeError('This source is asynchronous');
		} catch (error) { next = step.throw(error); continue; }
		next = step.next(value);
	}
}
export async function runAsync<T>(step: Step<T>): Promise<T> {
	for (let next = step.next(); ;) {
		if (next.done) return next.value;
		let value: unknown;
		try {
			value = next.value();
			if (isPromise(value)) value = await value;
		} catch (error) { next = step.throw(error); continue; }
		next = step.next(value);
	}
}
