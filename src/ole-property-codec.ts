/** [MS-OLEPS] TypedPropertyValue decoding and encoding. */
import { decodeVbaText, encodeVbaText, isVbaCodePageSupported } from './vba-codepage.js';
import {
	formatGuid,
	OLE_PROPERTY_TYPES,
	OlePropertyError,
	parseGuid,
	type OlePropertyScalar,
	type OlePropertyTypeName,
	type OlePropertyValue,
} from './ole-property-types.js';

const VECTOR = 0x1000, VARIANT = 0x0c, UTF16 = 1200;
const NAMES = new Map<number, OlePropertyTypeName>(
	Object.entries(OLE_PROPERTY_TYPES).map(([name, code]) => [code, name as OlePropertyTypeName]),
);
/** Decoded vector elements allowed in one stream; larger vectors stay raw. */
export const MAX_VECTOR_ELEMENTS = 65_536;
export interface VectorBudget { remaining: number }

const align = (length: number) => (length + 3) & ~3;

function decodeUtf16(bytes: Uint8Array): string {
	let text = '';
	for (let i = 0; i + 1 < bytes.length; i += 2) text += String.fromCharCode(bytes[i]! | (bytes[i + 1]! << 8));
	return text;
}
function encodeUtf16(text: string): Uint8Array {
	const bytes = new Uint8Array(text.length * 2), view = new DataView(bytes.buffer);
	for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
	return bytes;
}

/** Undefined when the code page is unsupported or the bytes are not valid in it. */
export function decodeCodePageText(bytes: Uint8Array, codePage: number | undefined): string | undefined {
	if (codePage === UTF16) return bytes.length % 2 ? undefined : decodeUtf16(bytes);
	if (codePage === undefined || !isVbaCodePageSupported(codePage)) return undefined;
	const text = decodeVbaText(bytes, codePage);
	if (text.includes('\ufffd')) {
		const back = encodeCodePageText(text, codePage);
		if (!back || back.length !== bytes.length || back.some((value, index) => value !== bytes[index])) return undefined;
	}
	return text;
}
/** Undefined when the code page is unsupported or cannot represent the text. */
export function encodeCodePageText(text: string, codePage: number | undefined): Uint8Array | undefined {
	if (codePage === UTF16) return encodeUtf16(text);
	if (codePage === undefined || !isVbaCodePageSupported(codePage)) return undefined;
	// TextEncoder would silently replace unpaired surrogates.
	if (/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(text)) return undefined;
	try { return encodeVbaText(text, codePage); } catch { return undefined; }
}

class Malformed extends Error {}

/** Bounded little-endian cursor; every read past the slot throws. */
class Reader {
	pos = 0;
	readonly view: DataView;
	constructor(readonly bytes: Uint8Array) { this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
	take(length: number): Uint8Array {
		if (length > this.bytes.length - this.pos) throw new Malformed();
		this.pos += length;
		return this.bytes.subarray(this.pos - length, this.pos);
	}
	at(length: number): number { this.take(length); return this.pos - length; }
	u32(): number { return this.view.getUint32(this.at(4), true); }
	/** Skip padding; a slot may end before its last value's padding does. */
	pad(length: number): void { this.pos = Math.min(this.bytes.length, this.pos + align(length) - length); }
}

function terminated(text: string | undefined, size: number): string {
	if (text === undefined || (size > 0 && !text.endsWith('\0'))) throw new Malformed();
	return text.replace(/\0+$/, '');
}

/** `packedStrings`: Office omits the padding of code page strings inside vectors ([MS-OSHARED] 2.3.3.1.5). */
function readScalar(reader: Reader, type: OlePropertyTypeName, codePage: number | undefined, padded: boolean, packedStrings: boolean): OlePropertyScalar {
	const { view } = reader;
	const small = (length: number) => { const at = reader.at(length); if (padded) reader.pad(length); return at; };
	switch (type) {
		case 'empty': case 'null': return { type };
		case 'i1': return { type, value: view.getInt8(small(1)) };
		case 'ui1': return { type, value: view.getUint8(small(1)) };
		case 'i2': return { type, value: view.getInt16(small(2), true) };
		case 'ui2': return { type, value: view.getUint16(small(2), true) };
		case 'bool': return { type, value: view.getUint16(small(2), true) !== 0 };
		case 'i4': case 'int': return { type, value: view.getInt32(reader.at(4), true) };
		case 'ui4': case 'uint': case 'error': return { type, value: reader.u32() };
		case 'r4': return { type, value: view.getFloat32(reader.at(4), true) };
		case 'r8': case 'date': return { type, value: view.getFloat64(reader.at(8), true) };
		case 'i8': case 'currency': return { type, value: view.getBigInt64(reader.at(8), true) };
		case 'ui8': case 'filetime': return { type, value: view.getBigUint64(reader.at(8), true) };
		case 'clsid': return { type, value: formatGuid(reader.take(16)) };
		case 'lpstr': case 'bstr': {
			const size = reader.u32(), text = terminated(decodeCodePageText(reader.take(size), codePage), size);
			if (!packedStrings) reader.pad(size);
			return { type, value: text };
		}
		case 'lpwstr': {
			const size = reader.u32() * 2, text = terminated(decodeUtf16(reader.take(size)), size);
			reader.pad(size);
			return { type, value: text };
		}
		case 'blob': case 'blob-object': {
			const size = reader.u32(), value = new Uint8Array(reader.take(size));
			reader.pad(size);
			return { type, value };
		}
		case 'clipboard': {
			const size = reader.u32();
			if (size < 4) throw new Malformed();
			const format = reader.u32(), value = new Uint8Array(reader.take(size - 4));
			reader.pad(size);
			return { type, format, value };
		}
	}
}

function readVector(raw: Uint8Array, elementCode: number, codePage: number | undefined, packed: boolean, budget: VectorBudget): OlePropertyValue {
	const reader = new Reader(raw);
	reader.pos = 4;
	const count = reader.u32(), elementType = elementCode === VARIANT ? 'variant' : NAMES.get(elementCode);
	if (!elementType || elementType === 'empty' || elementType === 'null' || count > raw.length - reader.pos || count > budget.remaining) throw new Malformed();
	const value: OlePropertyScalar[] = [];
	for (let i = 0; i < count; i++) {
		const type = elementType === 'variant' ? NAMES.get(reader.u32()) : elementType;
		if (!type) throw new Malformed();
		value.push(readScalar(reader, type, codePage, elementType === 'variant', packed));
	}
	// Reading aligned strings as packed ones (or the reverse) leaves stray bytes.
	const rest = raw.subarray(reader.pos);
	if (packed && rest.length > 3 && rest.some((byte) => byte !== 0)) throw new Malformed();
	budget.remaining -= count;
	return { type: 'vector', elementType, value };
}

export interface DecodedProperty {
	readonly value: OlePropertyValue;
	/** Vector strings were stored without padding, as Office writes them. */
	readonly packed?: boolean;
}

/** Decode one property slot: a type field, its value, and any trailing slack. Never throws. */
export function decodePropertySlot(raw: Uint8Array, codePage: number | undefined, budget: VectorBudget): DecodedProperty {
	const typeCode = raw.length >= 4 ? new DataView(raw.buffer, raw.byteOffset, 4).getUint32(0, true) : 0xffffffff;
	const attempt = (read: () => DecodedProperty): DecodedProperty | undefined => {
		try { return read(); } catch (error) { if (error instanceof Malformed) return undefined; throw error; }
	};
	const type = NAMES.get(typeCode);
	let decoded: DecodedProperty | undefined;
	if (type) decoded = attempt(() => {
		const reader = new Reader(raw);
		reader.pos = 4;
		return { value: readScalar(reader, type, codePage, true, false) };
	});
	else if (typeCode > VECTOR && typeCode < VECTOR * 2) {
		for (const packed of [true, false])
			decoded ??= attempt(() => ({ value: readVector(raw, typeCode - VECTOR, codePage, packed, budget), packed }));
	}
	return decoded ?? { value: { type: 'unknown', typeCode, data: new Uint8Array(raw.subarray(4)) } };
}

const invalid = (): never => { throw new OlePropertyError('invalid-property-value'); };
const INTEGER_RANGES: Partial<Record<OlePropertyTypeName, readonly [number, number, number]>> = {
	i1: [1, -0x80, 0x7f], ui1: [1, 0, 0xff], i2: [2, -0x8000, 0x7fff], ui2: [2, 0, 0xffff],
	i4: [4, -0x80000000, 0x7fffffff], int: [4, -0x80000000, 0x7fffffff],
	ui4: [4, 0, 0xffffffff], uint: [4, 0, 0xffffffff], error: [4, 0, 0xffffffff],
};

function concat(parts: readonly Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) { out.set(part, at); at += part.length; }
	return out;
}
function u32(...values: number[]): Uint8Array {
	const bytes = new Uint8Array(values.length * 4), view = new DataView(bytes.buffer);
	values.forEach((value, index) => view.setUint32(index * 4, value, true));
	return bytes;
}
const padding = (length: number) => new Uint8Array(align(length) - length);

function writeScalar(value: OlePropertyScalar, codePage: number | undefined, padded: boolean, packedStrings: boolean): Uint8Array {
	const range = INTEGER_RANGES[value?.type];
	const fixed = (length: number, write: (view: DataView) => void) => {
		const bytes = new Uint8Array(padded ? align(length) : length);
		write(new DataView(bytes.buffer));
		return bytes;
	};
	const text = (input: unknown) => typeof input === 'string' && !input.includes('\0') ? input : invalid();
	const sized = (bytes: Uint8Array) => bytes instanceof Uint8Array ? concat([u32(bytes.length), bytes, padding(bytes.length)]) : invalid();
	if (range) {
		const [length, min, max] = range, number = (value as { value: number }).value;
		if (!Number.isInteger(number) || number < min || number > max) invalid();
		return fixed(length, (view) => length === 1 ? view.setUint8(0, number & 0xff) : length === 2 ? view.setUint16(0, number & 0xffff, true) : view.setUint32(0, number >>> 0, true));
	}
	switch (value?.type) {
		case 'empty': case 'null': return new Uint8Array();
		case 'bool':
			if (typeof value.value !== 'boolean') invalid();
			return fixed(2, (view) => view.setUint16(0, value.value ? 0xffff : 0, true));
		case 'r4': case 'r8': case 'date': {
			if (typeof value.value !== 'number') invalid();
			return value.type === 'r4' ? fixed(4, (view) => view.setFloat32(0, value.value, true)) : fixed(8, (view) => view.setFloat64(0, value.value, true));
		}
		case 'i8': case 'currency':
			if (typeof value.value !== 'bigint' || BigInt.asIntN(64, value.value) !== value.value) invalid();
			return fixed(8, (view) => view.setBigInt64(0, value.value, true));
		case 'ui8': case 'filetime':
			if (typeof value.value !== 'bigint' || BigInt.asUintN(64, value.value) !== value.value) invalid();
			return fixed(8, (view) => view.setBigUint64(0, value.value, true));
		case 'clsid': return parseGuid(String(value.value)) ?? invalid();
		case 'lpstr': case 'bstr': {
			const content = text(value.value) + '\0';
			if (codePage === undefined) throw new OlePropertyError('missing-code-page');
			const bytes = encodeCodePageText(content, codePage);
			if (!bytes) throw new OlePropertyError('unencodable-text');
			return packedStrings ? concat([u32(bytes.length), bytes]) : sized(bytes);
		}
		case 'lpwstr': {
			const bytes = encodeUtf16(text(value.value) + '\0');
			return concat([u32(bytes.length / 2), bytes, padding(bytes.length)]);
		}
		case 'blob': case 'blob-object': return sized(value.value);
		case 'clipboard': {
			if (!(value.value instanceof Uint8Array) || !Number.isInteger(value.format) || value.format < 0 || value.format > 0xffffffff) invalid();
			return sized(concat([u32(value.format), value.value]));
		}
		default: return invalid();
	}
}

/** Encode a type field and value, padded to four bytes. Throws `OlePropertyError`. */
export function encodePropertySlot(value: OlePropertyValue, codePage: number | undefined, packed: boolean): Uint8Array {
	let body: Uint8Array, typeCode: number;
	if (value?.type === 'unknown') {
		if (!(value.data instanceof Uint8Array) || !Number.isInteger(value.typeCode) || value.typeCode < 0 || value.typeCode > 0xffff) invalid();
		typeCode = value.typeCode;
		body = value.data;
	} else if (value?.type === 'vector') {
		const { elementType } = value;
		const variant = elementType === 'variant';
		if (!Array.isArray(value.value) || value.value.length > MAX_VECTOR_ELEMENTS || elementType === 'empty' || elementType === 'null' ||
			(!variant && !(elementType in OLE_PROPERTY_TYPES))) invalid();
		typeCode = VECTOR + (variant ? VARIANT : OLE_PROPERTY_TYPES[elementType as OlePropertyTypeName]);
		body = concat([u32(value.value.length), ...value.value.flatMap((element) => {
			if (!variant && element?.type !== elementType) invalid();
			const bytes = writeScalar(element, codePage, variant, packed);
			return variant ? [u32(OLE_PROPERTY_TYPES[element.type]), bytes] : [bytes];
		})]);
	} else {
		body = writeScalar(value, codePage, true, false);
		typeCode = OLE_PROPERTY_TYPES[value.type];
	}
	return concat([u32(typeCode), body, padding(body.length)]);
}

/** Whether changing the code page changes this value's bytes. Undefined: cannot tell. */
export function usesCodePage(value: OlePropertyValue): boolean | undefined {
	if (value.type === 'lpstr' || value.type === 'bstr') return true;
	if (value.type === 'vector') return value.value.some((element) => element.type === 'lpstr' || element.type === 'bstr');
	if (value.type !== 'unknown') return false;
	const base = value.typeCode & 0x0fff;
	// DECIMAL plus every decoded type without code page text; anything else may hold some.
	const name = NAMES.get(base);
	return base === 0x0e || (name !== undefined && name !== 'lpstr' && name !== 'bstr') ? false : undefined;
}

/** Types [MS-OLEPS] 2.2 allows only in version 1 property sets. */
export function needsVersion1(value: OlePropertyValue): boolean {
	const newer = (type: string) => type === 'i1' || type === 'int' || type === 'uint';
	if (value.type === 'vector') return newer(value.elementType) || value.value.some((element) => newer(element.type));
	return value.type === 'unknown' ? (value.typeCode & 0x2000) !== 0 : newer(value.type);
}
