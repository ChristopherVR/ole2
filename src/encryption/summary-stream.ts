/**
 * The RC4 CryptoAPI encrypted summary stream ([MS-OFFCRYPTO] 2.3.5.4), named
 * `encryption` in DOC and XLS files and `EncryptedSummary` in PPT files. It
 * holds the encrypted document properties and, in workbooks, the streams and
 * storages that [MS-XLS] 2.2.10 moves into it.
 *
 * @module encryption/summary-stream
 */

import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from '../ole2-tree-write.js';
import { concatArrays, encodePasswordUtf16LE, uint32LE } from '../utils/ooxml-crypto-primitives.js';
import { Ole2PasswordError } from '../ole2-document-error.js';
import type { BlockCipher } from './ciphers.js';

const DESCRIPTOR = 16;
const MAX_ITEMS = 65535;

/** A root entry: a stream's bytes, or a storage as a compound file of its own. */
export interface SummaryItem {
	name: string;
	isStream: boolean;
	data: Uint8Array;
}

const corrupt = (): never => {
	throw new Ole2PasswordError('unsupported-encryption', 'The encrypted summary stream is malformed.');
};
const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);

export function readSummaryStream(stream: Uint8Array, cipher: BlockCipher): SummaryItem[] {
	if (stream.length < 12) corrupt();
	const head = viewOf(cipher.block(stream.subarray(0, 8), 0));
	const at = head.getUint32(0, true), size = head.getUint32(4, true);
	if (at < 8 || size < 4 || at + size > stream.length) corrupt();
	const table = cipher.block(stream.subarray(at, at + size), 0);
	const view = viewOf(table);
	const count = view.getUint32(0, true);
	if (count > MAX_ITEMS || count * DESCRIPTOR > size) corrupt();
	const items: SummaryItem[] = [];
	let pos = 4, total = 0;
	for (let i = 0; i < count; i++) {
		if (pos + DESCRIPTOR > size) corrupt();
		const start = view.getUint32(pos, true), length = view.getUint32(pos + 4, true);
		const block = view.getUint16(pos + 8, true), nameLength = table[pos + 10]!;
		const isStream = (table[pos + 11]! & 1) === 1;
		pos += DESCRIPTOR;
		total += length;
		// Overlapping items could otherwise multiply a small file.
		if (pos + nameLength * 2 + 2 > size || start < 8 || total > at - 8 || start + length > at)
			corrupt();
		let name = '';
		for (let c = 0; c < nameLength; c++) name += String.fromCharCode(view.getUint16(pos + c * 2, true));
		pos += nameLength * 2 + 2;
		if (!name || name.length > 31) corrupt();
		items.push({ name, isStream, data: cipher.block(stream.subarray(start, start + length), block) });
	}
	return items;
}

export function writeSummaryStream(items: readonly SummaryItem[], cipher: BlockCipher): Uint8Array {
	if (items.length > MAX_ITEMS) corrupt();
	const parts: Uint8Array[] = [], descriptors: Uint8Array[] = [uint32LE(items.length)];
	let at = 8;
	items.forEach(({ name, isStream, data }, block) => {
		const descriptor = new Uint8Array(DESCRIPTOR), view = viewOf(descriptor);
		view.setUint32(0, at, true);
		view.setUint32(4, data.length, true);
		view.setUint16(8, block, true);
		descriptor[10] = name.length;
		descriptor[11] = isStream ? 1 : 0;
		descriptors.push(descriptor, encodePasswordUtf16LE(`${name}\0`));
		parts.push(cipher.block(data, block));
		at += data.length;
	});
	const table = concatArrays(...descriptors);
	const head = concatArrays(uint32LE(at), uint32LE(table.length));
	return concatArrays(cipher.block(head, 0), ...parts, cipher.block(table, 0));
}

/** Turn root entries into summary items, a storage with everything below it. */
export function takeItems(nodes: readonly CompoundFileNode[], names: readonly string[]): SummaryItem[] {
	return names.map((name) => {
		const root = nodes.find((node) => node.path.length === 1 && node.path[0] === name)!;
		if (root.data) return { name, isStream: true, data: root.data };
		const inner = nodes
			.filter((node) => node.path.length > 1 && node.path[0] === name)
			.map((node) => ({ ...node, path: node.path.slice(1) }));
		return { name, isStream: false, data: buildCompoundFile(inner, { rootClsid: root.clsid, rootStateBits: root.stateBits }) };
	});
}

/** The inverse of {@link takeItems}. */
export function restoreItem(item: SummaryItem): CompoundFileNode[] {
	if (item.isStream) return [{ path: [item.name], data: item.data }];
	const { nodes, options } = listCompoundFile(item.data);
	return [
		{ path: [item.name], clsid: options.rootClsid, stateBits: options.rootStateBits },
		...nodes.map((node) => ({ ...node, path: [item.name, ...node.path] })),
	];
}
