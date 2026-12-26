/**
 * Reads and writes values in DER, the binary form of ASN.1 ([X.690]), as far
 * as certificates and signed data need it.
 *
 * @module der
 */

import { concatArrays } from './utils/ooxml-crypto-primitives.js';

/** One value. `all` has its tag and length in front of `body`. */
export interface DerItem {
	readonly tag: number;
	readonly body: Uint8Array;
	readonly all: Uint8Array;
}

export class DerError extends Error {}

/** Tags of the kinds that are used here. */
export const DER = { integer: 0x02, bits: 0x03, octets: 0x04, nothing: 0x05, id: 0x06, utf8: 0x0c, utcTime: 0x17, time: 0x18, bmp: 0x1e, sequence: 0x30, set: 0x31 } as const;
const MAX_ITEMS = 10_000;

/** The values that `data` consists of. */
export function derItems(data: Uint8Array): DerItem[] {
	const result: DerItem[] = [];
	for (let at = 0; at < data.length; ) {
		const from = at;
		const tag = data[at++]!;
		let size = data[at++] ?? 0x80;
		if (size & 0x80) {
			let count = size & 0x7f;
			// Indefinite lengths are not DER, and nothing here is longer than 4 bytes can say.
			if (!count || count > 4) throw new DerError('A length that DER does not have');
			for (size = 0; count--; ) size = size * 256 + (data[at++] ?? 0);
		}
		if (size > data.length - at || result.length >= MAX_ITEMS) throw new DerError('A value is longer than its place');
		result.push({ tag, body: data.subarray(at, at + size), all: data.subarray(from, at + size) });
		at += size;
	}
	return result;
}

/** The only value in `data`; what follows it is left out. */
export function derItem(data: Uint8Array, tag?: number): DerItem {
	const item = data.length ? derItems(derSpan(data))[0] : undefined;
	if (!item || (tag !== undefined && item.tag !== tag)) throw new DerError('A value of another kind');
	return item;
}
function derSpan(data: Uint8Array): Uint8Array {
	const first = data[1] ?? 0;
	const count = first & 0x80 ? first & 0x7f : 0;
	let size = first;
	if (count) {
		if (count > 4) throw new DerError('A length that DER does not have');
		size = 0;
		for (let i = 0; i < count; i++) size = size * 256 + (data[2 + i] ?? 0);
	}
	return data.subarray(0, 2 + count + size);
}

/** An object identifier, such as `2.5.4.3`. */
export function derId(body: Uint8Array): string {
	const parts: number[] = [];
	let value = 0;
	for (const byte of body) {
		value = value * 128 + (byte & 0x7f);
		if (byte & 0x80) continue;
		if (!parts.length) {
			const first = Math.min(2, Math.floor(value / 40));
			parts.push(first, value - first * 40);
		} else parts.push(value);
		value = 0;
	}
	return parts.join('.');
}

/** A value of any kind from its parts. */
export function der(tag: number, ...parts: readonly Uint8Array[]): Uint8Array {
	const body = concatArrays(...parts);
	const size: number[] = [];
	if (body.length < 0x80) size.push(body.length);
	else {
		for (let rest = body.length; rest; rest = Math.floor(rest / 256)) size.unshift(rest & 255);
		size.unshift(0x80 | size.length);
	}
	return concatArrays(Uint8Array.of(tag, ...size), body);
}

export function derIdOf(id: string): Uint8Array {
	const [first, second, ...rest] = id.split('.').map(Number);
	const bytes = [first! * 40 + second!, ...rest].flatMap((value) => {
		const out = [value % 128];
		for (let left = Math.floor(value / 128); left; left = Math.floor(left / 128)) out.unshift(0x80 | (left % 128));
		return out;
	});
	return der(DER.id, Uint8Array.from(bytes));
}

/** A set, whose members stand in the order of their bytes. */
export function derSet(...members: readonly Uint8Array[]): Uint8Array {
	const compare = (a: Uint8Array, b: Uint8Array): number => {
		for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i]! - b[i]!;
		return a.length - b.length;
	};
	return der(DER.set, ...[...members].sort(compare));
}

const CHARSETS: Readonly<Record<number, string>> = { [DER.utf8]: 'utf-8', [DER.bmp]: 'utf-16be' };
/** Text of any of the string kinds. */
export const derText = ({ tag, body }: DerItem): string => new TextDecoder(CHARSETS[tag] ?? 'windows-1252').decode(body);

/** A time in one of the two forms; undefined when it is not one. */
export function derTime({ tag, body }: DerItem): Date | undefined {
	const text = new TextDecoder().decode(body);
	const full = tag === DER.utcTime ? `${Number(text.slice(0, 2)) < 50 ? 20 : 19}${text}` : tag === DER.time ? text : '';
	const match = /^(\d{4})(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)?(?:\.\d+)?Z$/.exec(full);
	if (!match) return undefined;
	const [year, month, day, hour, minute, second] = match.slice(1).map((part) => Number(part ?? 0));
	const time = new Date(Date.UTC(year!, month! - 1, day, hour, minute, second));
	return Number.isNaN(time.getTime()) ? undefined : time;
}
