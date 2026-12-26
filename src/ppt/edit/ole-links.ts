/**
 * The stream that names the file of a linked OLE object ([MS-OLEDS] 2.3.3),
 * with the file moniker of [MS-OSHARED] 2.3.7.8.
 *
 * @module ppt/edit/ole-links
 */

import { ByteWriter } from '../writer/byte-writer.js';
import { viewOf } from './record-node.js';
import { refuse } from './text-body.js';

const bytesOf = (hex: string): Uint8Array => Uint8Array.from(hex.match(/../g)!, (byte) => Number.parseInt(byte, 16));
const FILE = '0303000000000000c000000000000046';
const ITEM = '0403000000000000c000000000000046';
const COMPOSITE = '0903000000000000c000000000000046';
/** Class of a storage that is a link. */
export const LINK_CLASS = bytesOf('0003000000000000c000000000000046');
const HEADER = 16;
const LINK_VERSION = 0x02000001;

interface Moniker {
	kind: string;
	/** Range behind the class identifier. */
	start: number;
	end: number;
}
interface LinkParts {
	absolute: Moniker | undefined;
	/** Everything behind the monikers: the class of the source and its times. */
	tail: number;
}
const classAt = (data: Uint8Array, at: number): string => Array.from(data.subarray(at, at + 16), (byte) => byte.toString(16).padStart(2, '0')).join('');

function readParts(data: Uint8Array): LinkParts | undefined {
	if (data.length < HEADER + 12) return undefined;
	const view = viewOf(data);
	if (view.getUint32(0, true) !== LINK_VERSION || !(view.getUint32(4, true) & 1)) return undefined;
	let at = HEADER;
	const next = (): Moniker | undefined | null => {
		if (at + 4 > data.length) return null;
		// The stored size counts its own four bytes.
		const size = view.getUint32(at, true);
		at += 4;
		if (!size) return undefined;
		if (size < 20 || size - 4 > data.length - at) return null;
		const moniker = { kind: classAt(data, at), start: at + 16, end: at + size - 4 };
		at = moniker.end;
		return moniker;
	};
	const [reserved, relative, absolute] = [next(), next(), next()];
	return reserved === null || relative === null || absolute === null ? undefined : { absolute, tail: at };
}
function filePath(data: Uint8Array, at: number, end: number): string | undefined {
	const view = viewOf(data);
	if (at + 6 > end) return undefined;
	const length = view.getUint32(at + 2, true);
	const wide = at + 6 + length + 24;
	if (length > end || wide > end) return undefined;
	const ansi = Array.from(data.subarray(at + 6, at + 6 + length), (code) => String.fromCharCode(code)).join('').replace(/\0.*$/s, '');
	if (wide + 10 > end) return ansi;
	const size = Math.min(view.getUint32(wide + 4, true), end - wide - 10) >> 1;
	if (!view.getUint32(wide, true) || !size) return ansi;
	return Array.from({ length: size }, (_, i) => String.fromCharCode(view.getUint16(wide + 10 + i * 2, true))).join('');
}
/** Path of the linked file, also when the link goes to a part of it. */
export function readLinkPath(data: Uint8Array): string | undefined {
	const absolute = readParts(data)?.absolute;
	if (absolute?.kind === FILE) return filePath(data, absolute.start, absolute.end);
	if (absolute?.kind === COMPOSITE && classAt(data, absolute.start + 4) === FILE) return filePath(data, absolute.start + 20, absolute.end);
	return undefined;
}

function fileMoniker(path: string): Uint8Array {
	const ansi = Uint8Array.from([...path].map((char) => (char.charCodeAt(0) < 0x80 ? char.charCodeAt(0) : 0x3f)).concat(0));
	const w = new ByteWriter().bytes(bytesOf(FILE)).u16(0).u32(ansi.length).bytes(ansi).u16(0xffff).u16(0xdead);
	w.bytes(new Uint8Array(20));
	const wide = new ByteWriter().utf16(path).toBytes();
	w.u32(wide.length + 6).u32(wide.length).u16(3).bytes(wide);
	return w.toBytes();
}
/** A file and an item in it, such as a range or a bookmark ([MS-OSHARED] 2.3.7.2 and 2.3.7.5). */
function partMoniker(path: string, item: string): Uint8Array {
	const plain = /^[\x20-\x7e]*$/.test(item);
	const ansi = Uint8Array.from([...item].map((char) => (char >= ' ' && char <= '~' ? char.charCodeAt(0) : 0x3f)).concat(0));
	// The UTF-16 text follows the ANSI one only where that cannot hold it.
	const wide = plain ? new Uint8Array() : new ByteWriter().utf16(item).toBytes();
	return new ByteWriter()
		.bytes(bytesOf(COMPOSITE)).u32(2).bytes(fileMoniker(path))
		.bytes(bytesOf(ITEM)).u32(2).u16(0x21).u32(ansi.length + wide.length).bytes(ansi).bytes(wide)
		.toBytes();
}
/** A link stream for a file, keeping the settings of an existing one. */
export function writeLinkPath(path: string, source: { clsid: Uint8Array; automatic: boolean; item?: string } | { stream: Uint8Array }): Uint8Array {
	const item = 'item' in source ? source.item : undefined;
	const moniker = item === undefined ? fileMoniker(path) : partMoniker(path, item);
	const w = new ByteWriter();
	if ('stream' in source) {
		const parts = readParts(source.stream) ?? refuse('Linked object has no readable link');
		if (parts.absolute && parts.absolute.kind !== FILE) refuse('Object is linked to a part of a file, which cannot be moved to another one');
		// The path relative to the presentation would lead back to the old file.
		return w.bytes(source.stream.subarray(0, HEADER)).u32(0).u32(0).u32(moniker.length + 4).bytes(moniker).bytes(source.stream.subarray(parts.tail)).toBytes();
	}
	return w
		.u32(LINK_VERSION)
		.u32(9)
		.u32(source.automatic ? 1 : 3) // when opened, or on request
		.u32(0)
		.u32(0)
		.u32(0)
		.u32(moniker.length + 4)
		.bytes(moniker)
		.u32(0xffffffff)
		.bytes(source.clsid)
		.u32(0)
		.u32(0xffffffff)
		.bytes(new Uint8Array(24))
		.toBytes();
}
