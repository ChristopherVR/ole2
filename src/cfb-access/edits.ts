/**
 * Edits of streams and storages on top of a transaction. What an edit does not
 * concern keeps its place and its bytes.
 *
 * @module cfb-access/edits
 */
import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import { ENDOFCHAIN, ENTRY_TYPE_ROOT, ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM, type Ole2DirectoryEntry } from '../ole2-parser-types.js';
import { writeFileTime } from '../ole2-filetime.js';
import { compareDirEntryNames, encodeName } from '../ole2-parser-write-helpers.js';
import { linkSiblings, validateName } from '../ole2-tree-layout.js';
import type { CompoundFileStreamData } from '../ole2-tree-parts.js';
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { upperCfbName } from '../utils/cfb-name.js';
import { auditContainer } from './audit.js';
import { isMini, MINI_SECTOR, placesOf, readStreamPart, streamRuns, type Container } from './container.js';
import { writeAt, type Step } from './io.js';
import { Runs } from './tables.js';
import { Transaction } from './transaction.js';

/** Metadata of a storage or stream, as in `CompoundFileNode`. */
export type CompoundFileEntryMetadata = Pick<CompoundFileNode, 'clsid' | 'stateBits' | 'created' | 'modified' | 'createdFileTime' | 'modifiedFileTime'>;

const refuse = (reason: string): never => { throw new UnsupportedOle2EditError(reason); };
const sizeOf = (data: CompoundFileStreamData): number => {
	const size = data instanceof Uint8Array ? data.length : data?.size;
	return Number.isSafeInteger(size) && size >= 0 ? size : refuse('invalid-stream-bytes');
};
const same = (a: string, b: string): boolean => upperCfbName(a) === upperCfbName(b);

/** Run an edit as a whole: when it fails, the file keeps its old content. */
export function* transact<T>(file: Container, clear: boolean, edit: (tx: Transaction) => Step<T>): Step<T> {
	if (file.interrupted) refuse('interrupted-edit: writing this file failed before');
	if (!file.source.write) refuse('read-only-source');
	yield* auditContainer(file);
	const tx = new Transaction(file);
	try {
		const result = yield* edit(tx);
		yield* tx.commit(clear);
		return result;
	} catch (error) {
		yield* tx.rollback();
		throw error;
	}
}

// --- streams ----------------------------------------------------------------

function* allocate(tx: Transaction, size: number, mini: boolean): Step<Runs> {
	const { file } = tx;
	if (!size) return new Runs();
	const runs = mini ? yield* tx.takeMini(Math.ceil(size / MINI_SECTOR)) : yield* tx.take(Math.ceil(size / file.sectorSize));
	yield* tx.link(mini ? file.miniFat : file.fat, runs);
	return runs;
}
const startOf = (runs: Runs): number => runs.length ? runs.at(0)[0] : ENDOFCHAIN;

/** Give a stream other content, in new sectors. */
export function* replaceStream(tx: Transaction, entry: Ole2DirectoryEntry, data: CompoundFileStreamData): Step<void> {
	const { file } = tx, size = sizeOf(data), mini = isMini(file, entry, size);
	const old = yield* streamRuns(file, entry), oldMini = isMini(file, entry);
	const runs = yield* allocate(tx, size, mini);
	yield* tx.fill(runs, data, mini);
	yield* (oldMini ? tx.releaseMini(old) : tx.release(old));
	tx.place(entry.id, startOf(runs), size);
}

/** Change the length of a stream. New bytes are zero, except from `keep` on, which the caller writes. */
export function* resizeStream(tx: Transaction, entry: Ole2DirectoryEntry, size: number, keep = size): Step<Runs> {
	const { file } = tx, old = yield* streamRuns(file, entry), oldMini = isMini(file, entry), mini = isMini(file, entry, size);
	const unit = mini ? MINI_SECTOR : file.sectorSize, table = mini ? file.miniFat : file.fat, needed = Math.ceil(size / unit);
	if (size === entry.size) return old;
	if (!size || !entry.size || mini !== oldMini) {
		// Only the part below the limit of the mini stream has to move.
		const kept = yield* readStreamPart(file, entry, 0, Math.min(size, entry.size)), runs = yield* allocate(tx, size, mini);
		yield* tx.put(runs, 0, kept, mini);
		if (keep > kept.length) yield* tx.zero(runs, kept.length, keep - kept.length, mini);
		yield* tx.zero(runs, size, needed * unit - size, mini);
		yield* (oldMini ? tx.releaseMini(old) : tx.release(old));
		tx.place(entry.id, startOf(runs), size);
		return runs;
	}
	if (size < entry.size) {
		const runs = old.first(needed);
		if (needed < old.length) {
			yield* table.set(runs.at(needed - 1)[0], ENDOFCHAIN);
			yield* (mini ? tx.releaseMini(old.from(needed)) : tx.release(old.from(needed)));
		}
		tx.loosen(runs, size, mini);
		tx.place(entry.id, entry.startSector, size);
		return runs;
	}
	const runs = new Runs().append(old);
	if (needed > old.length) {
		const added = mini ? yield* tx.takeMini(needed - old.length) : yield* tx.take(needed - old.length);
		yield* tx.link(table, added, old.at(old.length - 1)[0]);
		runs.append(added);
	}
	// The rest of the old last sector can hold anything.
	if (keep > entry.size) yield* tx.zero(runs, entry.size, keep - entry.size, mini);
	yield* tx.zero(runs, size, needed * unit - size, mini);
	tx.place(entry.id, entry.startSector, size);
	return runs;
}

/** Store bytes inside a stream or past its end, which moves with them. */
export function* writeStream(file: Container, entry: Ole2DirectoryEntry, offset: number, bytes: Uint8Array, clear = false): Step<void> {
	if (!Number.isSafeInteger(offset) || offset < 0 || !(bytes instanceof Uint8Array)) refuse('invalid-stream-bytes');
	if (!bytes.length) return;
	const end = offset + bytes.length;
	if (end > entry.size) {
		return yield* transact(file, clear, function* (tx) {
			const runs = yield* resizeStream(tx, entry, end, Math.min(offset, end)), mini = isMini(file, entry, end);
			yield* tx.put(runs, offset, bytes, mini);
		});
	}
	if (file.interrupted) refuse('interrupted-edit: writing this file failed before');
	if (!file.source.write) refuse('read-only-source');
	yield* auditContainer(file);
	let at = 0;
	for (const [place, size] of placesOf(file, yield* streamRuns(file, entry), offset, bytes.length, isMini(file, entry))) {
		yield* writeAt(file.source, place, bytes.subarray(at, at + size));
		at += size;
	}
	if (file.source.flush) yield () => file.source.flush!();
}

// --- storages ---------------------------------------------------------------

const childrenOf = (file: Container, parent: number): Ole2DirectoryEntry[] => file.entries.filter((entry) => entry.parentId === parent);

/** Build the tree of a storage's entries again. Only links and colours change. */
function relink(tx: Transaction, parent: number, children: readonly { readonly id: number; readonly name: string }[]): void {
	const nodes = [...children].sort((a, b) => compareDirEntryNames(a.name, b.name)).map(({ id }) => ({ id, left: 0, right: 0, color: 1 }));
	tx.slot(parent).setUint32(76, linkSiblings(nodes), true);
	for (const { id, left, right, color } of nodes) {
		const view = tx.slot(id);
		view.setUint32(68, left, true);
		view.setUint32(72, right, true);
		view.setUint8(67, color);
	}
}
function writeName(view: DataView, name: string): void {
	new Uint8Array(view.buffer, view.byteOffset, 64).fill(0);
	new Uint8Array(view.buffer, view.byteOffset, 64).set(encodeName(name));
	view.setUint16(64, (name.length + 1) * 2, true);
}
function checkedName(name: string): string {
	try { validateName(name); } catch { refuse('invalid-entry-name'); }
	return name;
}
function storage(entry: Ole2DirectoryEntry | undefined): Ole2DirectoryEntry {
	if (!entry) return refuse('entry-not-found');
	return entry.type === ENTRY_TYPE_STORAGE || entry.type === ENTRY_TYPE_ROOT ? entry : refuse('not-a-storage');
}

export function writeMetadata(tx: Transaction, entry: Pick<Ole2DirectoryEntry, 'id' | 'type'>, metadata: CompoundFileEntryMetadata): void {
	const view = tx.slot(entry.id), { clsid, stateBits } = metadata;
	if (clsid) {
		if (clsid.length !== 16) refuse('invalid-clsid');
		new Uint8Array(view.buffer, view.byteOffset + 80, 16).set(clsid);
	}
	if (stateBits !== undefined) view.setUint32(96, stateBits >>> 0, true);
	// [MS-CFB] 2.6.3: the root entry's creation time must be zero.
	if (entry.type !== ENTRY_TYPE_ROOT && ('created' in metadata || 'createdFileTime' in metadata)) { view.setBigUint64(100, 0n); writeFileTime(view, 100, metadata.created, metadata.createdFileTime); }
	if ('modified' in metadata || 'modifiedFileTime' in metadata) { view.setBigUint64(108, 0n); writeFileTime(view, 108, metadata.modified, metadata.modifiedFileTime); }
}

/** Add a stream, or a storage when there is no content. */
export function* createEntry(tx: Transaction, parent: Ole2DirectoryEntry | undefined, name: string, data: CompoundFileStreamData | undefined, metadata: CompoundFileEntryMetadata = {}): Step<void> {
	const { file } = tx, host = storage(parent), children = childrenOf(file, host.id);
	checkedName(name);
	if (children.some((child) => same(child.name, name))) refuse('entry-already-exists');
	const id = yield* tx.newSlot(), type = data === undefined ? ENTRY_TYPE_STORAGE : ENTRY_TYPE_STREAM;
	tx.emptySlot(id);
	const view = tx.slot(id);
	writeName(view, name);
	view.setUint8(66, type);
	writeMetadata(tx, { id, type }, metadata);
	if (data !== undefined) {
		const size = sizeOf(data), mini = size < file.cutoff, runs = yield* allocate(tx, size, mini);
		yield* tx.fill(runs, data, mini);
		tx.place(id, startOf(runs), size);
	}
	relink(tx, host.id, [...children, { id, name }]);
}

/** Remove an entry with everything in it. */
export function* deleteEntry(tx: Transaction, entry: Ole2DirectoryEntry): Step<void> {
	const { file } = tx;
	if (entry.type === ENTRY_TYPE_ROOT) refuse('root-edit-not-supported');
	const gone: Ole2DirectoryEntry[] = [entry];
	for (let i = 0; i < gone.length; i++) if (gone[i]!.type === ENTRY_TYPE_STORAGE) gone.push(...childrenOf(file, gone[i]!.id));
	for (const item of gone) if (item.type === ENTRY_TYPE_STREAM) {
		const runs = yield* streamRuns(file, item);
		yield* (isMini(file, item) ? tx.releaseMini(runs) : tx.release(runs));
	}
	relink(tx, entry.parentId, childrenOf(file, entry.parentId).filter(({ id }) => id !== entry.id));
	for (const { id } of gone) tx.emptySlot(id);
}

/** Put an entry into another storage, under another name, or both. */
export function* moveEntry(tx: Transaction, entry: Ole2DirectoryEntry, parent: Ole2DirectoryEntry | undefined, name: string): Step<void> {
	const { file } = tx, host = storage(parent);
	if (entry.type === ENTRY_TYPE_ROOT) refuse('root-edit-not-supported');
	checkedName(name);
	for (let at: Ole2DirectoryEntry | undefined = host; at; at = file.entries.find(({ id }) => id === at!.parentId)) if (at.id === entry.id) refuse('move-into-descendant');
	const others = childrenOf(file, host.id).filter(({ id }) => id !== entry.id);
	if (others.some((child) => same(child.name, name))) refuse('entry-already-exists');
	if (host.id !== entry.parentId) relink(tx, entry.parentId, childrenOf(file, entry.parentId).filter(({ id }) => id !== entry.id));
	writeName(tx.slot(entry.id), name);
	relink(tx, host.id, [...others, { id: entry.id, name }]);
}

/** Overwrite with zeros what no stream uses: free sectors, free mini sectors and the rest of last sectors. */
export function* clearUnused(file: Container): Step<void> {
	if (!file.source.write) refuse('read-only-source');
	yield* auditContainer(file);
	const tx = new Transaction(file), minis = Math.floor(file.root.size / MINI_SECTOR);
	const free = yield* file.fat.free(file.sectorCount);
	yield* tx.zero(free, 0, free.length * file.sectorSize, false);
	const freeMini = yield* file.miniFat.free(minis);
	yield* tx.zero(freeMini, 0, freeMini.length * MINI_SECTOR, true);
	for (const entry of file.entries) {
		if (entry.type !== ENTRY_TYPE_STREAM && entry.type !== ENTRY_TYPE_ROOT) continue;
		const runs = yield* streamRuns(file, entry), mini = isMini(file, entry), unit = mini ? MINI_SECTOR : file.sectorSize;
		yield* tx.zero(runs, entry.size, runs.length * unit - entry.size, mini);
	}
	if (file.source.flush) yield () => file.source.flush!();
}
