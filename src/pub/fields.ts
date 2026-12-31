/**
 * Tagged fields, the building block of both Publisher streams.
 *
 * Every value is an identifier byte, a type byte and a payload. The type
 * gives the payload size, or says that a 32-bit length (counting itself)
 * precedes it. Bit 1 of the type only tells the Quill text stream's fields
 * from those of the Contents stream and does not change the size.
 *
 * There is no published specification: the layout was established by comparing
 * files that Publisher 16 saved before and after single changes.
 *
 * @module pub/fields
 */

export class PubFormatError extends Error {
	constructor(message: string) {
		super(message);
		this.name = 'PubFormatError';
	}
}

/** Type bytes without the Quill bit. */
export const FT = {
	/** A placeholder or false. */
	none: 0x00,
	true: 0x08,
	short: 0x10,
	word: 0x18,
	long: 0x20,
	pair: 0x28,
	guid: 0x38,
	digest: 0x48,
	/** Index of a script tag or similar four byte value. */
	tag: 0x58,
	/** Reference to an object that another object owns. */
	link: 0x68,
	/** Reference to an object that this one owns. */
	own: 0x70,
	/** An empty array slot. */
	empty: 0x78,
	blob: 0x80,
	struct: 0x88,
	structs: 0x90,
	point: 0x98,
	array: 0xa0,
	/** Position in the Contents stream. */
	position: 0xb8,
	text: 0xc0,
} as const;

/** Set in the type of every field of the Quill stream. */
export const QUILL = 0x02;
/** Ninth bit of the field number, which only files of Publisher 98 and 2000 use. */
const HIGH_ID = 0x01;
const baseOf = (type: number): number => type & ~(QUILL | HIGH_ID);

const FIXED: Readonly<Record<number, number>> = {
	[FT.none]: 0,
	[FT.true]: 0,
	[FT.short]: 2,
	[FT.word]: 2,
	[FT.long]: 4,
	[FT.pair]: 8,
	[FT.guid]: 16,
	[FT.digest]: 24,
	[FT.tag]: 4,
	[FT.link]: 4,
	[FT.own]: 4,
	[FT.empty]: 0,
	[FT.position]: 4,
};
const NESTED: ReadonlySet<number> = new Set([FT.struct, FT.structs, FT.point, FT.array]);
const MAX_DEPTH = 24;

/** One field. `fields` is set for a container, `data` for everything else. */
export interface PubField {
	readonly id: number;
	readonly type: number;
	readonly data?: Uint8Array;
	readonly fields?: readonly PubField[];
}

export interface FieldBudget {
	fields: number;
}
export const DEFAULT_FIELD_BUDGET = 2_000_000;

export const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
/** A number of 32 bits. Fields are read so often that a view for each would take most of the time of an edit. */
const readUint32 = (bytes: Uint8Array, at: number): number => (bytes[at]! | (bytes[at + 1]! << 8) | (bytes[at + 2]! << 16) | (bytes[at + 3]! << 24)) >>> 0;

/** Parse the fields in [start, end); payloads are views on `bytes`. */
export function parseFields(
	bytes: Uint8Array,
	start = 0,
	end = bytes.length,
	budget: FieldBudget = { fields: DEFAULT_FIELD_BUDGET },
	depth = 0,
): PubField[] {
	if (depth > MAX_DEPTH) throw new PubFormatError('Publisher fields are nested too deeply');
	if (start < 0 || end > bytes.length || start > end)
		throw new PubFormatError('Publisher fields exceed their stream');
	const fields: PubField[] = [];
	for (let at = start; at < end; ) {
		if (--budget.fields < 0) throw new PubFormatError('Publisher field budget exceeded');
		if (end - at < 2) throw new PubFormatError('Truncated Publisher field');
		const type = bytes[at + 1]!;
		const id = bytes[at]! | ((type & HIGH_ID) << 8);
		const base = baseOf(type);
		at += 2;
		const size = FIXED[base];
		if (size !== undefined) {
			if (size > end - at) throw new PubFormatError('Truncated Publisher field');
			fields.push({ id, type, data: bytes.subarray(at, at + size) });
			at += size;
			continue;
		}
		if (base !== FT.blob && base !== FT.text && !NESTED.has(base))
			throw new PubFormatError(`Unknown Publisher field type 0x${type.toString(16)}`);
		if (end - at < 4) throw new PubFormatError('Truncated Publisher field');
		const length = readUint32(bytes, at);
		if (length < 4 || length > end - at) throw new PubFormatError('Invalid Publisher field length');
		if (NESTED.has(base))
			fields.push({ id, type, fields: parseFields(bytes, at + 4, at + length, budget, depth + 1) });
		else fields.push({ id, type, data: bytes.subarray(at + 4, at + length) });
		at += length;
	}
	return fields;
}

const isFixed = (type: number): boolean => FIXED[baseOf(type)] !== undefined;
const sizeOf = (field: PubField): number => {
	const body = field.fields ? fieldsSize(field.fields) : field.data!.length;
	return 2 + (isFixed(field.type) ? body : 4 + body);
};
export const fieldsSize = (fields: readonly PubField[]): number =>
	fields.reduce((sum, field) => sum + sizeOf(field), 0);

function write(out: Uint8Array, view: DataView, at: number, fields: readonly PubField[]): number {
	for (const field of fields) {
		out[at] = field.id & 0xff;
		out[at + 1] = field.type;
		if (!isFixed(field.type)) view.setUint32(at + 2, sizeOf(field) - 2, true);
		else if (field.data!.length !== FIXED[baseOf(field.type)])
			throw new PubFormatError('Publisher field has the wrong size');
		at += isFixed(field.type) ? 2 : 6;
		if (field.fields) at = write(out, view, at, field.fields);
		else {
			out.set(field.data!, at);
			at += field.data!.length;
		}
	}
	return at;
}
export function encodeFields(fields: readonly PubField[]): Uint8Array {
	const out = new Uint8Array(fieldsSize(fields));
	write(out, viewOf(out), 0, fields);
	return out;
}
/** Fields preceded by their 32-bit length, which counts itself. */
export function encodeBlock(fields: readonly PubField[]): Uint8Array {
	const out = new Uint8Array(4 + fieldsSize(fields));
	const view = viewOf(out);
	view.setUint32(0, out.length, true);
	write(out, view, 4, fields);
	return out;
}
/** Read a length-prefixed run of fields at `at`. */
export function parseBlock(
	bytes: Uint8Array,
	at: number,
	budget?: FieldBudget,
	end = bytes.length,
): { fields: PubField[]; end: number } {
	if (at < 0 || end - at < 4) throw new PubFormatError('Publisher block exceeds its stream');
	const length = readUint32(bytes, at);
	if (length < 4 || length > end - at) throw new PubFormatError('Invalid Publisher block length');
	return { fields: parseFields(bytes, at + 4, at + length, budget), end: at + length };
}

export const u16 = (value: number): Uint8Array => new Uint8Array([value & 255, (value >>> 8) & 255]);
export const u32 = (value: number): Uint8Array => new Uint8Array([value & 255, (value >>> 8) & 255, (value >>> 16) & 255, (value >>> 24) & 255]);
export const wordField = (id: number, value: number, type: number = FT.word): PubField => ({
	id,
	type,
	data: u16(value),
});
export const longField = (id: number, value: number, type: number = FT.long): PubField => ({
	id,
	type,
	data: u32(value),
});
export const trueField = (id: number, type: number = FT.true): PubField => ({
	id,
	type,
	data: new Uint8Array(),
});
export const structField = (id: number, fields: readonly PubField[], type: number = FT.struct): PubField => ({
	id,
	type,
	fields,
});
export function textField(id: number, text: string): PubField {
	const data = new Uint8Array(text.length * 2);
	const view = viewOf(data);
	for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
	return { id, type: FT.text, data };
}

export const fieldOf = (fields: readonly PubField[] | undefined, id: number): PubField | undefined =>
	fields?.find((field) => field.id === id);
export function numberOf(fields: readonly PubField[] | undefined, id: number): number | undefined {
	const data = fieldOf(fields, id)?.data;
	if (!data) return undefined;
	if (data.length === 4) return readUint32(data, 0);
	return data.length === 2 ? data[0]! | (data[1]! << 8) : undefined;
}
export function signedOf(fields: readonly PubField[] | undefined, id: number): number | undefined {
	const data = fieldOf(fields, id)?.data;
	if (!data) return undefined;
	if (data.length === 4) return viewOf(data).getInt32(0, true);
	return data.length === 2 ? viewOf(data).getInt16(0, true) : undefined;
}
export const isTrue = (fields: readonly PubField[] | undefined, id: number): boolean => {
	const field = fieldOf(fields, id);
	return field !== undefined && (field.type & ~QUILL) === FT.true;
};
export function utf16Of(data: Uint8Array): string {
	const view = viewOf(data);
	const parts: string[] = [];
	let part = '';
	for (let at = 0; at + 1 < data.length; at += 2) {
		part += String.fromCharCode(view.getUint16(at, true));
		if (part.length === 4096) {
			parts.push(part);
			part = '';
		}
	}
	return parts.join('') + part;
}
/** A string field without its terminator. */
export function textOf(fields: readonly PubField[] | undefined, id: number): string | undefined {
	const field = fieldOf(fields, id);
	return field?.data && (field.type & ~QUILL) === FT.text ? utf16Of(field.data).replace(/\0$/, '') : undefined;
}
export const childrenOf = (fields: readonly PubField[] | undefined, id: number): readonly PubField[] =>
	fieldOf(fields, id)?.fields ?? [];

/** Replace, add (in identifier order) or, with undefined, remove one field. */
export function withField(fields: readonly PubField[], id: number, value: PubField | undefined): PubField[] {
	const at = fields.findIndex((field) => field.id === id);
	if (at >= 0) return value ? fields.map((field, i) => (i === at ? value : field)) : fields.filter((_, i) => i !== at);
	if (!value) return [...fields];
	const before = fields.findIndex((field) => field.id > id);
	const next = [...fields];
	next.splice(before < 0 ? next.length : before, 0, value);
	return next;
}
export const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
	a.length === b.length && a.every((value, i) => value === b[i]);
export function joinBytes(parts: readonly Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		out.set(part, at);
		at += part.length;
	}
	return out;
}
