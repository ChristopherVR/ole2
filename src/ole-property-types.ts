/** Typed [MS-OLEPS] property values shared by the property-set reader and editor. */

/** Property types decoded into JavaScript values, with their [MS-OLEPS] codes. */
export const OLE_PROPERTY_TYPES = {
	empty: 0x00, null: 0x01, i2: 0x02, i4: 0x03, r4: 0x04, r8: 0x05, currency: 0x06, date: 0x07,
	bstr: 0x08, error: 0x0a, bool: 0x0b, decimal: 0x0e, i1: 0x10, ui1: 0x11, ui2: 0x12, ui4: 0x13, i8: 0x14, ui8: 0x15,
	int: 0x16, uint: 0x17, lpstr: 0x1e, lpwstr: 0x1f, filetime: 0x40, blob: 0x41, stream: 0x42, storage: 0x43,
	'streamed-object': 0x44, 'stored-object': 0x45, 'blob-object': 0x46, clipboard: 0x47, clsid: 0x48, 'versioned-stream': 0x49,
} as const;
export type OlePropertyTypeName = keyof typeof OLE_PROPERTY_TYPES;

export type OlePropertyScalar =
	| { readonly type: 'empty' | 'null' }
	| { readonly type: 'i1' | 'i2' | 'i4' | 'int' | 'ui1' | 'ui2' | 'ui4' | 'uint' | 'error' | 'r4' | 'r8'; readonly value: number }
	/** `date` is an OLE Automation date: days since 1899-12-30. */
	| { readonly type: 'date'; readonly value: number }
	/** `currency` counts ten-thousandths; `filetime` counts 100 ns ticks since 1601-01-01 UTC. */
	| { readonly type: 'i8' | 'ui8' | 'currency' | 'filetime'; readonly value: bigint }
	/** `value` divided by 10 to the power of `scale` (0 to 28); 96 bits and a sign. */
	| { readonly type: 'decimal'; readonly value: bigint; readonly scale: number }
	| { readonly type: 'bool'; readonly value: boolean }
	/** `lpstr` and `bstr` are stored in the property set's code page, `lpwstr` in UTF-16. */
	| { readonly type: 'lpstr' | 'bstr' | 'lpwstr'; readonly value: string }
	| { readonly type: 'blob' | 'blob-object'; readonly value: Uint8Array }
	/** `format` is the unsigned clipboard tag (0xFFFFFFFF: Windows format number at the start of `value`). */
	| { readonly type: 'clipboard'; readonly format: number; readonly value: Uint8Array }
	/** Uppercase GUID without braces. */
	| { readonly type: 'clsid'; readonly value: string }
	/** Name of the stream or storage that holds the value, next to the stream of a
	 * property set that is a storage of its own ([MS-OLEPS] 2.22). Always `prop` and the property id. */
	| { readonly type: 'stream' | 'storage' | 'streamed-object' | 'stored-object'; readonly value: string }
	| { readonly type: 'versioned-stream'; readonly version: string; readonly value: string };

/** `lowerBound` is the index of the first element. */
export interface OleArrayDimension { readonly size: number; readonly lowerBound: number }

export type OlePropertyValue =
	| OlePropertyScalar
	| { readonly type: 'vector'; readonly elementType: OlePropertyTypeName | 'variant'; readonly value: readonly OlePropertyScalar[] }
	/** An Automation array of 1 to 31 dimensions. `value` holds the elements in stored order, in which
	 * the index of the first dimension changes fastest. */
	| { readonly type: 'array'; readonly elementType: OlePropertyTypeName | 'variant'; readonly dimensions: readonly OleArrayDimension[]; readonly value: readonly OlePropertyScalar[] }
	/** A type [MS-OLEPS] does not define, or a value that does not match its type.
	 * `data` holds every stored byte after the type field, padding included. */
	| { readonly type: 'unknown'; readonly typeCode: number; readonly data: Uint8Array };

export interface OleProperty {
	readonly id: number;
	/** Name from the property set's dictionary. */
	readonly name?: string;
	readonly value: OlePropertyValue;
}

export interface OlePropertySet {
	/** Uppercase FMTID without braces. */
	readonly fmtid: string;
	readonly codePage?: number;
	/** Every property except the dictionary, in stored order. The code page is property 1. */
	readonly properties: readonly OleProperty[];
}

export interface OlePropertySetStream {
	readonly version: number;
	readonly systemIdentifier: number;
	readonly clsid: string;
	readonly propertySets: readonly OlePropertySet[];
	/** What is wrong with a damaged stream; absent for a sound one. */
	readonly damage?: readonly OlePropertyDamage[];
}

/** One defect of a stream that is readable in part. */
export interface OlePropertyDamage {
	/** Property set concerned. */
	readonly fmtid: string;
	/** Property concerned. It is not listed, except for a `duplicate-id`, of which the first is, and a `shared-value`. */
	readonly id?: number;
	/** `set-position`: the set starts outside the stream or inside another one and is not listed.
	 * `set-size`: the set reaches past the end of the stream or has more properties than room for them.
	 * `property-offset`: the value is not inside its set.
	 * `shared-value`: the property points at the value of another one. */
	readonly reason: 'set-position' | 'set-size' | 'property-offset' | 'duplicate-id' | 'shared-value';
}

export interface OlePropertyReadOptions {
	/** Read what is left of a damaged stream and list its defects in `damage`, instead of nothing. */
	readonly allowDamaged?: boolean;
}

export interface OlePropertyEditOptions {
	/** Edit a stream that is damaged in part: what could not be read is left out of the result.
	 * Without it such a stream refuses with `invalid-property-set`. */
	readonly dropDamaged?: boolean;
}

/** Set (or, without `value`, delete) one property, addressed by id or dictionary name. */
export interface OlePropertyEdit {
	readonly fmtid: string;
	readonly id?: number;
	readonly name?: string;
	readonly value?: OlePropertyValue;
}

export type OlePropertyEditFailure =
	| 'invalid-property-set'
	| 'unsupported-property-set'
	| 'invalid-property-id'
	| 'invalid-property-name'
	| 'invalid-property-value'
	| 'missing-code-page'
	| 'unencodable-text'
	| 'property-set-too-large';

export type OlePropertyEditResult =
	| { ok: true; bytes: Uint8Array }
	| { ok: false; bytes: Uint8Array; reason: OlePropertyEditFailure };

/** Internal control flow of the property-set editor; public functions return its reason. */
export class OlePropertyError extends Error {
	constructor(readonly reason: OlePropertyEditFailure) { super(`OLE property set: ${reason}`); this.name = 'OlePropertyError'; }
}

export const FMTID_SUMMARY_INFORMATION = 'F29F85E0-4FF9-1068-AB91-08002B27B3D9';
export const FMTID_DOCUMENT_SUMMARY_INFORMATION = 'D5CDD502-2E9C-101B-9397-08002B2CF9AE';
export const FMTID_USER_DEFINED_PROPERTIES = 'D5CDD505-2E9C-101B-9397-08002B2CF9AE';

// GUIDs store their first three groups little-endian.
const GUID_ORDER = [3, 2, 1, 0, 5, 4, 7, 6, 8, 9, 10, 11, 12, 13, 14, 15];
export function formatGuid(bytes: Uint8Array): string {
	const hex = GUID_ORDER.map((index) => bytes[index]!.toString(16).padStart(2, '0')).join('').toUpperCase();
	return [hex.slice(0, 8), hex.slice(8, 12), hex.slice(12, 16), hex.slice(16, 20), hex.slice(20)].join('-');
}
/** Accepts upper or lower case, with or without braces. */
export function parseGuid(text: string): Uint8Array | undefined {
	const match = /^\{?([0-9a-f]{8})-([0-9a-f]{4})-([0-9a-f]{4})-([0-9a-f]{4})-([0-9a-f]{12})\}?$/i.exec(text);
	if (!match) return undefined;
	const hex = match.slice(1).join(''), bytes = new Uint8Array(16);
	GUID_ORDER.forEach((target, index) => { bytes[target] = parseInt(hex.slice(index * 2, index * 2 + 2), 16); });
	return bytes;
}
