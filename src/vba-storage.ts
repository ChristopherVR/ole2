/**
 * Flattens a VBA project root storage, given as compound-file bytes (with an
 * optional storage path such as `['Macros']` or `['_VBA_PROJECT_CUR']`) or
 * as a live `CfbStorage`, into entries relative to that storage. Uses the
 * package's CFB reader and reads only the streams below the project
 * storage; the walk is bounded by entry count, depth and bytes, and any
 * container failure surfaces as `VbaError('malformed-storage')`.
 *
 * @module vba-storage
 */

import { upperCfbName } from './utils/cfb-name.js';
import type { CfbStorage } from './cfb-storage.js';
import { parseOle2 } from './ole2-parser-read.js';
import { ENTRY_TYPE_ROOT, ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM, type Ole2DirectoryEntry } from './ole2-parser-types.js';
import { VbaError, type VbaBudget } from './vba-limits.js';
import type { VbaPreservedEntry } from './vba-model.js';

export interface VbaStorageTree {
	entries: VbaPreservedEntry[];
	rootClsid?: Uint8Array;
	/** The original compound file when the input was bytes whose root is the project. */
	original?: Uint8Array;
}

const upper = (path: readonly string[]) => path.map(upperCfbName).join('/');
const nonZero = (clsid: Uint8Array | undefined) => (clsid && clsid.some(byte => byte !== 0) ? new Uint8Array(clsid) : undefined);

function entry(path: string[], data: Uint8Array | undefined, clsid: Uint8Array | undefined, stateBits: number | undefined): VbaPreservedEntry {
	const out: VbaPreservedEntry = { path };
	if (data) out.data = data;
	const id = nonZero(clsid);
	if (id) out.clsid = id;
	if (stateBits) out.stateBits = stateBits;
	return out;
}

/** Run a container operation, reporting any non-VBA failure as a malformed storage. */
export function containerCall<T>(what: string, operation: () => T): T {
	try {
		return operation();
	} catch (error) {
		if (error instanceof VbaError) throw error;
		throw new VbaError('malformed-storage', `${what}: ${error instanceof Error ? error.message : String(error)}`);
	}
}

/** Read the project storage from compound-file bytes, reading only the streams below it. */
export function vbaTreeFromBytes(bytes: Uint8Array, storagePath: readonly string[], budget: VbaBudget): VbaStorageTree {
	return containerCall('Not a readable compound file', () => {
		const file = parseOle2(bytes);
		const container = file.findEntry(storagePath);
		if (!container || (container.type !== ENTRY_TYPE_STORAGE && container.type !== ENTRY_TYPE_ROOT)) {
			throw new VbaError('missing-stream', `No storage ${storagePath.join('/') || '(root)'} in the compound file`);
		}
		const prefix = container.path ?? [];
		const prefixKey = upper(prefix);
		const { limits } = budget;
		const inside: Ole2DirectoryEntry[] = [];
		for (const item of file.entries) {
			if (!item.path || item.path.length <= prefix.length || upper(item.path.slice(0, prefix.length)) !== prefixKey) continue;
			if (item.type !== ENTRY_TYPE_STORAGE && item.type !== ENTRY_TYPE_STREAM) continue;
			if (inside.length >= limits.maxEntries) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxEntries');
			if (item.path.length - prefix.length > limits.maxDepth) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxDepth');
			inside.push(item);
		}
		const entries = inside.map(item => {
			const path = item.path!.slice(prefix.length);
			if (item.type !== ENTRY_TYPE_STREAM) return entry(path, undefined, item.clsid, item.stateBits);
			// Charge the declared size before reading the stream.
			budget.charge(item.size, path.join('/'));
			const data = file.getStreamById(item.id);
			if (!data) throw new VbaError('malformed-storage', `Stream ${path.join('/')} cannot be read`);
			return entry(path, data, item.clsid, item.stateBits);
		});
		const rootClsid = nonZero(container.clsid);
		return { entries, ...(rootClsid ? { rootClsid } : {}), ...(prefix.length ? {} : { original: new Uint8Array(bytes) }) };
	});
}

/** Read the project storage from a live `CfbStorage` handle. */
export function vbaTreeFromStorage(storage: CfbStorage, budget: VbaBudget): VbaStorageTree {
	return containerCall('Unreadable project storage', () => {
		const { limits } = budget;
		const entries: VbaPreservedEntry[] = [];
		const walk = (current: CfbStorage, path: string[]) => {
			if (path.length >= limits.maxDepth) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxDepth');
			for (const child of current.children) {
				if (entries.length >= limits.maxEntries) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxEntries');
				const childPath = [...path, child.name];
				const meta = child.entry;
				if (child.kind === 'storage' && meta.type === ENTRY_TYPE_STORAGE) {
					entries.push(entry(childPath, undefined, meta.clsid, meta.stateBits));
					walk(child, childPath);
				} else if (child.kind === 'stream' && meta.type === ENTRY_TYPE_STREAM) {
					budget.charge(meta.size, childPath.join('/'));
					entries.push(entry(childPath, child.bytes, meta.clsid, meta.stateBits));
				}
			}
		};
		walk(storage, []);
		const rootClsid = nonZero(storage.entry.clsid);
		return { entries, ...(rootClsid ? { rootClsid } : {}) };
	});
}

/** Case-insensitive stream lookup over a flattened tree, indexed once. */
export function vbaStreamIndex(entries: readonly VbaPreservedEntry[]): (path: readonly string[]) => Uint8Array | undefined {
	const index = new Map<string, Uint8Array>();
	for (const item of entries) if (item.data && !index.has(upper(item.path))) index.set(upper(item.path), item.data);
	return path => index.get(upper(path));
}
