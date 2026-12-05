/**
 * Flattens a VBA project root storage, given as compound-file bytes (with an
 * optional storage path such as `['Macros']` or `['_VBA_PROJECT_CUR']`) or
 * as a live `CfbStorage`, into entries relative to that storage. Uses the
 * package's CFB reader; the walk is bounded by entry count, depth and bytes.
 *
 * @module vba-storage
 */

import type { CfbStorage } from './cfb-storage.js';
import { listCompoundFile } from './ole2-tree-write.js';
import { ENTRY_TYPE_STORAGE, ENTRY_TYPE_STREAM } from './ole2-parser-types.js';
import { VbaError, type VbaBudget } from './vba-limits.js';
import type { VbaPreservedEntry } from './vba-model.js';

export interface VbaStorageTree {
	entries: VbaPreservedEntry[];
	rootClsid?: Uint8Array;
	/** The original compound file when the input was bytes whose root is the project. */
	original?: Uint8Array;
}

const upper = (path: readonly string[]) => path.map(name => name.toUpperCase());
const nonZero = (clsid: Uint8Array | undefined) => (clsid && clsid.some(byte => byte !== 0) ? new Uint8Array(clsid) : undefined);

function entry(path: string[], data: Uint8Array | undefined, clsid: Uint8Array | undefined, stateBits: number | undefined): VbaPreservedEntry {
	const out: VbaPreservedEntry = { path };
	if (data) out.data = data;
	const id = nonZero(clsid);
	if (id) out.clsid = id;
	if (stateBits) out.stateBits = stateBits;
	return out;
}

/** Read the project storage from compound-file bytes. */
export function vbaTreeFromBytes(input: Uint8Array | ArrayBuffer, storagePath: readonly string[], budget: VbaBudget): VbaStorageTree {
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	let listed: ReturnType<typeof listCompoundFile>;
	try {
		listed = listCompoundFile(bytes);
	} catch (error) {
		throw new VbaError('malformed-storage', `Not a readable compound file: ${error instanceof Error ? error.message : String(error)}`);
	}
	const prefix = upper(storagePath);
	const inside = listed.nodes.filter(node => node.path.length > prefix.length && prefix.every((name, index) => node.path[index]!.toUpperCase() === name));
	if (prefix.length && !listed.nodes.some(node => node.path.length === prefix.length && upper(node.path).join('/') === prefix.join('/') && !node.data)) {
		throw new VbaError('missing-stream', `No storage ${storagePath.join('/')} in the compound file`);
	}
	const { limits } = budget;
	if (inside.length > limits.maxEntries) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxEntries');
	const entries: VbaPreservedEntry[] = [];
	for (const node of inside) {
		const path = node.path.slice(prefix.length);
		if (path.length > limits.maxDepth) throw new VbaError('limit-exceeded', 'VBA storage exceeds maxDepth');
		if (node.data) budget.charge(node.data.length, path.join('/'));
		entries.push(entry(path, node.data, node.clsid, node.stateBits));
	}
	const container = prefix.length ? listed.nodes.find(node => upper(node.path).join('/') === prefix.join('/')) : undefined;
	const rootClsid = nonZero(prefix.length ? container?.clsid : listed.options.rootClsid);
	return { entries, ...(rootClsid ? { rootClsid } : {}), ...(prefix.length ? {} : { original: new Uint8Array(bytes) }) };
}

/** Read the project storage from a live `CfbStorage` handle. */
export function vbaTreeFromStorage(storage: CfbStorage, budget: VbaBudget): VbaStorageTree {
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
}

/** Case-insensitive stream lookup in a flattened tree. */
export function findVbaStream(entries: readonly VbaPreservedEntry[], path: readonly string[]): VbaPreservedEntry | undefined {
	const key = upper(path).join('/');
	return entries.find(item => item.data && upper(item.path).join('/') === key);
}
