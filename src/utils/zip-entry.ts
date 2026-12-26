/**
 * Reads one file of a ZIP archive, such as a part of an Office Open XML package.
 *
 * @module utils/zip-entry
 */

import { inflateRaw } from '../doc-inflate.js';

const MAX_SIZE = 1 << 24;
const MAX_ENTRIES = 20000;
const viewOf = (data: Uint8Array): DataView => new DataView(data.buffer, data.byteOffset, data.byteLength);

/** A file of a ZIP archive whose name matches; undefined for damaged or encrypted archives. */
export function zipEntry(zip: Uint8Array, name: RegExp): Uint8Array | undefined {
	const view = viewOf(zip);
	let end = zip.length - 22;
	for (const least = Math.max(0, end - 65535); end >= least && view.getUint32(end, true) !== 0x06054b50; ) end--;
	if (end < 0 || view.getUint32(end, true) !== 0x06054b50) return undefined;
	let at = view.getUint32(end + 16, true);
	const count = Math.min(MAX_ENTRIES, view.getUint16(end + 10, true));
	for (let i = 0; i < count && at + 46 <= zip.length && view.getUint32(at, true) === 0x02014b50; i++) {
		const [flags, method, packed, size] = [view.getUint16(at + 8, true), view.getUint16(at + 10, true), view.getUint32(at + 20, true), view.getUint32(at + 24, true)];
		const [length, extra, comment, local] = [view.getUint16(at + 28, true), view.getUint16(at + 30, true), view.getUint16(at + 32, true), view.getUint32(at + 42, true)];
		if (name.test(String.fromCharCode(...zip.subarray(at + 46, at + 46 + Math.min(length, 260))))) {
			if (flags & 1 || size > MAX_SIZE || local + 30 > zip.length || view.getUint32(local, true) !== 0x04034b50) return undefined;
			const start = local + 30 + view.getUint16(local + 26, true) + view.getUint16(local + 28, true);
			if (start + packed > zip.length) return undefined;
			if (method === 0) return zip.slice(start, start + packed);
			return method === 8 ? inflateRaw(zip.subarray(start, start + packed), 0, size) : undefined;
		}
		at += 46 + length + extra + comment;
	}
	return undefined;
}
