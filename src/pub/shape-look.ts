/**
 * What the modules for effects share. Publisher spreads the properties of an
 * effect over the first and the third property table of a shape ([MS-ODRAW]
 * 2.2.9 and 2.2.11), and some switches exist in both with different bits.
 *
 * @module pub/shape-look
 */

import { atom } from '../ppt/edit/record-node.js';
import { shapeColor } from '../ppt/edit/shape-colors.js';
import { getProp, getProps } from '../ppt/edit/shape-props.js';
import type { PptColor } from '../ppt/edit/text-format.js';
import { ART, type ArtNode } from './escher.js';
import { joinBytes, u16, u32, viewOf } from './fields.js';
import { refusePub } from './refusal.js';

export const EMU = 12700;
export const points = (value: number): number => Math.round((value / EMU) * 1000) / 1000;
export const isNumber = (value: unknown, low: number, high: number): value is number => typeof value === 'number' && value >= low && value <= high;
/** 16.16 fixed point. */
export const FIXED = 65536;
export const fraction = (value: number): number => Math.round(((value | 0) / FIXED) * 10000) / 10000;
export type Changes = Map<number, number | undefined>;

/** Set simple properties in one of the tables of a shape. */
function setIn(shape: ArtNode, type: number, changes: ReadonlyMap<number, number | undefined>): void {
	let table = shape.children!.find((node) => node.type === type);
	if (!table) {
		table = atom(type, new Uint8Array(), 0, 3);
		const after = type === ART.properties ? ART.info : ART.properties;
		shape.children!.splice(shape.children!.findIndex((node) => node.type === after) + 1, 0, table);
	}
	const data = table.data!;
	const size = table.instance * 6;
	if (size > data.length) refusePub('The shape has a damaged property table');
	const view = viewOf(data);
	const entries = Array.from({ length: table.instance }, (_, i) => ({ op: view.getUint16(i * 6, true), bytes: data.subarray(i * 6, i * 6 + 6) })).filter(({ op }) => {
		if (!changes.has(op & 0x3fff)) return true;
		if (op & 0x8000) refusePub('The shape has an unexpected property');
		return false;
	});
	for (const [id, value] of changes) if (value !== undefined) entries.push({ op: id, bytes: joinBytes([u16(id), u32(value >>> 0)]) });
	entries.sort((a, b) => (a.op & 0x3fff) - (b.op & 0x3fff));
	table.instance = entries.length;
	table.data = joinBytes([...entries.map((entry) => entry.bytes), data.subarray(size)]);
}
export const setPrimary = (shape: ArtNode, changes: ReadonlyMap<number, number | undefined>): void => setIn(shape, ART.properties, changes);
export const setTertiary = (shape: ArtNode, changes: ReadonlyMap<number, number | undefined>): void => setIn(shape, ART.tertiary, changes);

/** Value of a simple property in the last table, which can repeat one of the first. */
export const readTertiary = (shape: ArtNode, id: number): number | undefined =>
	getProp({ ...shape, children: shape.children!.filter((node) => node.type === ART.tertiary) }, id);

/** Publisher does not look into the defaults of the drawing for what a shape leaves out, but takes the ones of [MS-ODRAW]. */
export const propOf = (shape: ArtNode, id: number, fallback: number): number => getProp(shape, id) ?? fallback;
/** A switch counts only where the bit beside it says that it is stated. */
export function flagOf(shape: ArtNode, id: number, bit: number, fallback = false): boolean {
	for (const value of getProps(shape, id)) if (value & (bit << 16)) return (value & bit) !== 0;
	return fallback;
}
/** The switches of one table with some of them changed. */
export function withFlags(shape: ArtNode, table: 'first' | 'third', id: number, mask: number, bits: number): number {
	const type = table === 'first' ? ART.properties : ART.tertiary;
	const old = getProp({ ...shape, children: shape.children!.filter((node) => node.type === type) }, id) ?? 0;
	return ((old & ~mask) | (mask << 16) | bits) >>> 0;
}
export const colorOf = (shape: ArtNode, id: number, fallback: string, scheme: readonly string[]): { readonly color?: PptColor } => {
	const color = shapeColor(getProp(shape, id), fallback, scheme);
	return color ? { color: Object.freeze(color) } : {};
};
/** Check one number of a change; undefined stays undefined. */
export function checked(value: unknown, low: number, high: number, what: string): number | undefined {
	if (value !== undefined && !isNumber(value, low, high)) refusePub(`${what} must be ${low} to ${high}`);
	return value as number | undefined;
}
/** Refuse a change that is no object or has a member this version does not know. */
export function checkChange(change: unknown, keys: readonly string[], what: string): void {
	if (typeof change !== 'object' || change === null) refusePub(`${what} must be an object or null`);
	for (const key of Object.keys(change)) if (!keys.includes(key)) refusePub(`Unknown setting ${key} of ${what.toLowerCase()}`);
}
