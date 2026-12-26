/**
 * Typed errors and resource limits for the [MS-OVBA] VBA project codec.
 *
 * Every VBA byte is untrusted input: the reader bounds decompressed sizes,
 * record lengths, module and reference counts and the storage walk, and
 * throws a `VbaError` instead of allocating without limit or looping.
 *
 * @module vba-limits
 */

/** Why a VBA operation failed. */
export type VbaErrorCode =
	| 'malformed-compression'
	| 'malformed-dir'
	| 'malformed-project'
	| 'malformed-storage'
	| 'missing-stream'
	| 'limit-exceeded'
	| 'unencodable-text'
	| 'wrong-password'
	| 'malformed-form'
	| 'malformed-signature'
	| 'invalid-form'
	| 'invalid-model';

/** Error thrown for malformed VBA data, exceeded limits or an invalid model. */
export class VbaError extends Error {
	readonly code: VbaErrorCode;
	constructor(code: VbaErrorCode, message: string) {
		super(message);
		this.name = 'VbaError';
		this.code = code;
	}
}

/** Resource limits for reading untrusted VBA projects. */
export interface VbaLimits {
	/** Largest decompressed size of one stream (dir, module source). */
	readonly maxStreamBytes: number;
	/** Largest sum of decompressed bytes across the whole project. */
	readonly maxTotalBytes: number;
	/** Largest number of modules in the dir stream. */
	readonly maxModules: number;
	/** Largest number of references in the dir stream. */
	readonly maxReferences: number;
	/** Largest single dir record payload or PROJECT text line. */
	readonly maxRecordBytes: number;
	/** Largest number of storages and streams visited below the project root. */
	readonly maxEntries: number;
	/** Deepest storage nesting visited below the project root. */
	readonly maxDepth: number;
}

/** Defaults that comfortably fit real projects while bounding hostile input. */
export const DEFAULT_VBA_LIMITS: VbaLimits = Object.freeze({
	maxStreamBytes: 16 * 1024 * 1024,
	maxTotalBytes: 64 * 1024 * 1024,
	maxModules: 2048,
	maxReferences: 1024,
	maxRecordBytes: 64 * 1024,
	maxEntries: 8192,
	maxDepth: 32,
});

const positive = (name: keyof VbaLimits, value: unknown): number => {
	if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) {
		throw new VbaError('invalid-model', `VBA limit ${name} must be a non-negative integer`);
	}
	return value;
};

/** Merge caller limits over the defaults, validating each value. */
export function resolveVbaLimits(limits: Partial<VbaLimits> = {}): VbaLimits {
	const out = { ...DEFAULT_VBA_LIMITS };
	for (const key of Object.keys(DEFAULT_VBA_LIMITS) as (keyof VbaLimits)[]) {
		const value = limits[key];
		if (value !== undefined) out[key] = positive(key, value);
	}
	return Object.freeze(out);
}

/** Tracks the total decompressed budget across one read. */
export class VbaBudget {
	#used = 0;
	constructor(readonly limits: VbaLimits) {}
	/** Charge `bytes` against the total, throwing when it is exceeded. */
	charge(bytes: number, what: string): void {
		this.#used += bytes;
		if (this.#used > this.limits.maxTotalBytes) {
			throw new VbaError('limit-exceeded', `VBA project exceeds maxTotalBytes while reading ${what}`);
		}
	}
	/** Bytes still available to the next decompression. */
	get remaining(): number {
		return Math.max(0, this.limits.maxTotalBytes - this.#used);
	}
}

/**
 * Byte input as a same-realm `Uint8Array`, or undefined. Accepts any
 * `Uint8Array` or `ArrayBuffer`, including ones from another realm (a vm
 * context or jsdom window) that fail `instanceof`.
 */
export function asVbaBytes(value: unknown): Uint8Array | undefined {
	const tag = Object.prototype.toString.call(value);
	if (ArrayBuffer.isView(value)) {
		if (tag !== '[object Uint8Array]') return undefined;
		return value instanceof Uint8Array ? value : new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
	}
	if (tag === '[object ArrayBuffer]') return new Uint8Array(value as ArrayBuffer);
	return undefined;
}
