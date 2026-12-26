/**
 * Compound files of any size. A file is read and edited where it is, a part at
 * a time: neither the file nor one of its streams has to fit in memory.
 *
 * Reference: [MS-CFB]
 *
 * @module cfb-file
 */
import { openContainer, readStreamPart, type Container } from './cfb-access/container.js';
import { clearUnused, createEntry, deleteEntry, moveEntry, replaceStream, resizeStream, transact, writeMetadata, writeStream, type CompoundFileEntryMetadata } from './cfb-access/edits.js';
import { runAsync, sourceOf, type CompoundFileInput, type Step } from './cfb-access/io.js';
import type { Transaction } from './cfb-access/transaction.js';
import { findDirectoryEntry } from './ole2-directory.js';
import { UnsupportedOle2EditError } from './ole2-document-error.js';
import { ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM, type Ole2DirectoryEntry, type Ole2ParseWarning } from './ole2-parser-types.js';
import type { CompoundFilePartsNode, CompoundFileStreamData, CompoundFileStreamSource } from './ole2-tree-parts.js';
import type { CompoundFileBuildOptions } from './ole2-tree-write.js';

export { CompoundFileIoError } from './cfb-access/io.js';
export type { CompoundFileBlob, CompoundFileHandle, CompoundFileInput, CompoundFileSource, CompoundFileSyncHandle, CompoundFileTarget } from './cfb-access/io.js';
export type { CompoundFileEntryMetadata } from './cfb-access/edits.js';

/** Path of names from the root down, or the names joined by `/`. */
export type CompoundFilePath = string | readonly string[];

export interface CompoundFileOpenOptions {
	/** Overwrite with zeros what an edit releases. Without it the old bytes stay in the file until it is written anew. */
	readonly clearReleased?: boolean;
}

const PART = 0x100000;

/** A stream of a large file. It can be passed as the content of a stream in another file. */
export class CompoundFileStreamReader implements CompoundFileStreamSource {
	readonly #read: (offset: number, length: number) => Promise<Uint8Array>;
	constructor(
		readonly path: readonly string[],
		readonly size: number,
		read: (offset: number, length: number) => Promise<Uint8Array>,
	) { this.#read = read; Object.freeze(this); }
	/** Up to `length` bytes from `offset` on; fewer at the end of the stream. */
	async read(offset = 0, length = this.size - offset): Promise<Uint8Array> {
		if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0) throw new RangeError('A position in a stream is a whole number of bytes');
		return this.#read(offset, Math.max(0, Math.min(length, this.size - offset)));
	}
	/** The stream from start to end, or a range of it. */
	async *parts(options: { readonly offset?: number; readonly length?: number; readonly partSize?: number } = {}): AsyncGenerator<Uint8Array, void, undefined> {
		const { offset = 0, length = this.size - offset, partSize = PART } = options;
		if (!Number.isSafeInteger(partSize) || partSize < 1) throw new RangeError('A part has at least one byte');
		for (let at = offset, end = Math.min(this.size, offset + length); at < end; at += partSize) yield await this.read(at, Math.min(partSize, end - at));
	}
}

/**
 * An open compound file. Memory holds the directory and a few pages of the
 * allocation tables; an edit also holds the table pages it changes, four bytes
 * for each sector that is added or released.
 *
 * Edits go straight to the file, one after the other. What they do not concern
 * keeps its place. New content is written first and the tables last, so an edit
 * that is refused or whose content fails leaves the file as it was; an
 * interruption while the tables are written, such as a power failure, does not.
 * With `clearReleased` an edit can be stored although clearing its old bytes
 * fails; the `CompoundFileIoError` says so, and `clearUnused()` clears them later.
 */
export class CompoundFile {
	readonly #file: Container;
	readonly #clear: boolean;
	#queue: Promise<unknown> = Promise.resolve();
	readonly #direct = new Set<Promise<unknown>>();
	/** @internal Use `openCompoundFile`. */
	constructor(file: Container, options: CompoundFileOpenOptions) {
		this.#file = file;
		this.#clear = options.clearReleased === true;
		file.settle = () => Promise.allSettled(this.#direct);
	}

	get size(): number { return this.#file.source.size; }
	get majorVersion(): 3 | 4 { return this.#file.majorVersion; }
	/** Storages and streams as they are now, as in `parseCompoundFile`. */
	get entries(): Ole2DirectoryEntry[] { return this.#file.entries.map((entry) => ({ ...entry, clsid: new Uint8Array(entry.clsid), ...(entry.path ? { path: [...entry.path] } : {}) })); }
	/** Irregularities that reading accepts. Edits refuse a file that has any. */
	get warnings(): Ole2ParseWarning[] { return this.#file.warnings.map((warning) => ({ ...warning })); }
	/** Whether the source can be written. */
	get writable(): boolean { return this.#file.source.write !== undefined; }
	findEntry(path: CompoundFilePath): Ole2DirectoryEntry | undefined {
		const found = findDirectoryEntry(this.#file.entries, path);
		return found && this.entries.find(({ id }) => id === found.id);
	}

	/** A stream to read in parts; undefined when there is none. It belongs to the content at this moment: after an edit of the stream, ask for it again. */
	stream(path: CompoundFilePath): CompoundFileStreamReader | undefined {
		const entry = findDirectoryEntry(this.#file.entries, path);
		return entry?.type === ENTRY_TYPE_STREAM && entry.path ? this.#reader(entry) : undefined;
	}
	#reader(entry: Ole2DirectoryEntry): CompoundFileStreamReader {
		const { id, startSector, size } = entry;
		return new CompoundFileStreamReader(Object.freeze([...entry.path!]), size, (offset, length) => this.#read(function* (this: CompoundFile) {
			const current = this.#file.entries.find((item) => item.id === id);
			if (!current || current.type !== ENTRY_TYPE_STREAM || current.startSector !== startSector || current.size !== size) throw new UnsupportedOle2EditError('stale-stream');
			return yield* readStreamPart(this.#file, current, offset, length);
		}.bind(this)));
	}
	/**
	 * Everything in the file as input for `buildCompoundFileParts`, which writes it anew in parts:
	 * compacted, in another version, or with entries added and left out. Streams are read while the parts are taken.
	 */
	nodes(): { nodes: CompoundFilePartsNode[]; options: CompoundFileBuildOptions } {
		const { root, majorVersion, entries } = this.#file, nodes: CompoundFilePartsNode[] = [];
		for (const entry of entries) {
			if (!entry.path?.length || (entry.type !== ENTRY_TYPE_STORAGE && entry.type !== ENTRY_TYPE_STREAM)) continue;
			nodes.push({
				path: [...entry.path], ...(entry.type === ENTRY_TYPE_STREAM ? { data: this.#reader(entry) } : {}), stateBits: entry.stateBits, created: entry.created, modified: entry.modified,
				createdFileTime: entry.createdFileTime, modifiedFileTime: entry.modifiedFileTime, clsid: entry.clsid.some((byte) => byte !== 0) ? new Uint8Array(entry.clsid) : undefined,
			});
		}
		return { nodes, options: { majorVersion, rootClsid: new Uint8Array(root.clsid), rootStateBits: root.stateBits, rootModified: root.modified, rootModifiedFileTime: root.modifiedFileTime } };
	}

	/** Overwrite part of a stream where it is. Bytes past its end make it longer; a gap before them is filled with zeros. */
	write(path: CompoundFilePath, offset: number, bytes: Uint8Array): Promise<void> {
		return this.#run(function* (this: CompoundFile) { yield* writeStream(this.#file, this.#stream(path), offset, bytes, this.#clear); }.bind(this));
	}
	/** Cut a stream, or make it longer with zeros. */
	resize(path: CompoundFilePath, size: number): Promise<void> {
		if (!Number.isSafeInteger(size) || size < 0) return Promise.reject(new RangeError('A stream has a whole number of bytes'));
		return this.#edit((tx) => resizeStream(tx, this.#stream(path), size));
	}
	/** Give a stream other content, from bytes or in parts. The old content is released when all of the new one is stored. */
	replace(path: CompoundFilePath, data: CompoundFileStreamData): Promise<void> {
		return this.#edit((tx) => replaceStream(tx, this.#stream(path), data));
	}
	/** Add a stream to an existing storage. */
	createStream(path: readonly string[], data: CompoundFileStreamData = new Uint8Array(0), metadata?: CompoundFileEntryMetadata): Promise<void> {
		return this.#edit((tx) => createEntry(tx, this.#parent(path), path.at(-1)!, data, metadata));
	}
	createStorage(path: readonly string[], metadata?: CompoundFileEntryMetadata): Promise<void> {
		return this.#edit((tx) => createEntry(tx, this.#parent(path), path.at(-1)!, undefined, metadata));
	}
	/** Remove a stream, or a storage with everything in it. */
	delete(path: CompoundFilePath): Promise<void> {
		return this.#edit((tx) => deleteEntry(tx, this.#entry(path)));
	}
	rename(path: CompoundFilePath, name: string): Promise<void> {
		return this.#edit((tx) => { const entry = this.#entry(path); return moveEntry(tx, entry, this.#file.entries.find(({ id }) => id === entry.parentId), name); });
	}
	/** Put an entry at another path. The storage it goes to must exist. */
	move(path: CompoundFilePath, destination: readonly string[]): Promise<void> {
		return this.#edit((tx) => moveEntry(tx, this.#entry(path), this.#parent(destination), destination.at(-1)!));
	}
	/** Change the class identifier, state bits or times of an entry; `[]` is the root. */
	setMetadata(path: CompoundFilePath, metadata: CompoundFileEntryMetadata): Promise<void> {
		return this.#edit(function* (this: CompoundFile, tx: Transaction): Step<void> { writeMetadata(tx, this.#entry(path), metadata); }.bind(this));
	}
	/** Overwrite with zeros everything that no stream uses, such as what earlier edits have released. */
	clearUnused(): Promise<void> { return this.#run(() => clearUnused(this.#file)); }

	#entry(path: CompoundFilePath): Ole2DirectoryEntry {
		const entry = findDirectoryEntry(this.#file.entries, path);
		if (!entry) throw new UnsupportedOle2EditError('entry-not-found');
		return entry;
	}
	#stream(path: CompoundFilePath): Ole2DirectoryEntry {
		const entry = this.#entry(path);
		if (entry.type !== ENTRY_TYPE_STREAM) throw new UnsupportedOle2EditError('not-a-stream');
		return entry;
	}
	#parent(path: readonly string[]): Ole2DirectoryEntry {
		if (!Array.isArray(path) || !path.length) throw new UnsupportedOle2EditError('invalid-entry-path');
		return this.#entry(path.slice(0, -1));
	}
	#edit(edit: (tx: Transaction) => Step<unknown>): Promise<void> {
		return this.#run(function* (this: CompoundFile) { yield* transact(this.#file, this.#clear, edit); }.bind(this));
	}
	/** The content of a new stream can come from this file: such reads do not wait for the edit, which waits for them. */
	#read<T>(step: () => Step<T>): Promise<T> {
		if (!this.#file.feeding) return this.#run(step);
		const result = runAsync(step());
		this.#direct.add(result);
		const done = () => { this.#direct.delete(result); };
		result.then(done, done);
		return result;
	}
	/** One step at a time: reads never see an edit that is half done. */
	#run<T>(step: () => Step<T>): Promise<T> {
		const result = this.#queue.then(() => runAsync(step()));
		this.#queue = result.catch(() => undefined);
		return result;
	}
}

/**
 * Open a compound file without loading it: from a `Blob` or `File`, a file
 * handle of Node.js, a `FileSystemSyncAccessHandle` of a browser, or any object
 * that reads bytes at a position. With a handle, or an object that has `write`,
 * the file can also be edited. The caller closes the handle.
 */
export async function openCompoundFile(input: CompoundFileInput, options: CompoundFileOpenOptions = {}): Promise<CompoundFile> {
	const source = await sourceOf(input);
	return new CompoundFile(await runAsync(openContainer(source)), options);
}
