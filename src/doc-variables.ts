/**
 * Document variables: names and values a document keeps for its macros and
 * DOCVARIABLE fields ([MS-DOC] 2.9.298 StwUser).
 *
 * @module doc-variables
 */
import { refuse } from './doc-edit-error.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';

export interface DocVariable {
	readonly name: string;
	readonly value: string;
}

const VARIABLES = 60;

function readAll(src: EditSource): (DocVariable & { readonly extra: readonly number[] })[] {
	const { fc, lcb } = src.ctx.pair(VARIABLES);
	if (!lcb) return [];
	const bad = () => refuse(`invalid-table-${VARIABLES}`);
	const b = src.ctx.table.subarray(fc, fc + lcb);
	const u16 = (at: number) => (at + 2 > b.length ? bad() : b[at]! | (b[at + 1]! << 8));
	const text = (at: number) => {
		const n = u16(at);
		if (at + 2 + n * 2 > b.length) bad();
		return { text: Array.from({ length: n }, (_, i) => String.fromCharCode(u16(at + 2 + i * 2))).join(''), next: at + 2 + n * 2 };
	};
	if (u16(0) !== 0xffff) bad();
	const count = u16(2), size = u16(4);
	let at = 6;
	const names = Array.from({ length: Math.min(count, b.length) }, () => {
		const { text: name, next } = text(at);
		if (next + size > b.length) bad();
		at = next + size;
		return { name, extra: [...b.subarray(next, next + size)] };
	});
	return names.map(({ name, extra }) => {
		const { text: value, next } = text(at);
		at = next;
		return { name, value, extra };
	});
}

export const readVariables = (src: EditSource): DocVariable[] => readAll(src).map(({ name, value }) => ({ name, value }));

/** Set a variable, or delete it with `undefined`. Names compare without case. */
export function setVariable(src: EditSource, name: unknown, value: unknown): EditOutcome {
	const fits = (v: unknown): v is string => typeof v === 'string' && v.length <= 0xfffe;
	if (!fits(name) || !name || (value !== undefined && !fits(value))) return refuse('invalid-variable');
	const all = readAll(src);
	const at = all.findIndex((v) => v.name.toLowerCase() === name.toLowerCase());
	const next = value === undefined ? all.filter((_, i) => i !== at)
		: at < 0 ? [...all, { name, value, extra: [0, 0, 0, 0] }] : all.map((v, i) => (i === at ? { ...v, value } : v));
	if (next.length > 0xfffe) refuse('resource-limit');
	const word = (n: number) => [n & 255, n >>> 8];
	const text = (s: string) => [...word(s.length), ...Array.from({ length: s.length }, (_, i) => word(s.charCodeAt(i))).flat()];
	const table = next.length ? Uint8Array.from([
		...word(0xffff), ...word(next.length), ...word(4),
		...next.flatMap((v) => [...text(v.name), ...Array.from({ length: 4 }, (_, i) => v.extra[i] ?? 0)]), ...next.flatMap((v) => text(v.value)),
	]) : null;
	return { bytes: writeEdit(src, { tables: new Map([[VARIABLES, table]]) }), text: src.ctx.text, moves: [] };
}
