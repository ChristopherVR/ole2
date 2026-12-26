/**
 * Font and alignment of the text of ActiveX controls ([MS-OFORMS] 2.3).
 *
 * @module ppt/edit/control-font
 */

import { ByteWriter } from '../writer/byte-writer.js';
import { viewOf } from './record-node.js';
import { refuse } from './text-body.js';

export interface PptControlFont {
	/** Name of the typeface; undefined for the usual one of Microsoft Forms. */
	readonly name?: string;
	/** Points. */
	readonly size: number;
	readonly bold: boolean;
	readonly italic: boolean;
	readonly underline: boolean;
	readonly strikethrough: boolean;
}
export type PptControlTextAlign = 'left' | 'center' | 'right';

/** Name, bit in the mask and size of each value. */
const FIELDS = [
	['name', 0, 4],
	['effects', 1, 4],
	['height', 2, 4],
	['charset', 4, 1],
	['pitch', 5, 1],
	['align', 6, 1],
	['weight', 7, 2],
] as const;
type Name = (typeof FIELDS)[number][0];
export type TextState = Partial<Record<Exclude<Name, 'name'>, number>> & { name?: string };
const COMPRESSED = 0x80000000;
/** fAutoColor. Office sets it with every style, and draws the text a little differently without it. */
const AUTO_COLOR = 0x40000000;
const EFFECTS = { bold: 1, italic: 2, underline: 4, strikethrough: 8 } as const;
const ALIGN: Readonly<Record<PptControlTextAlign, number>> = { left: 1, right: 2, center: 3 };
const DEFAULT_HEIGHT = 160;

/** Values at the start of `data` with the bytes they take; undefined when they are of another form. */
export function readText(data: Uint8Array): { state: TextState; size: number } | undefined {
	if (data.length < 8) return undefined;
	const view = viewOf(data);
	const size = 4 + view.getUint16(2, true);
	const mask = view.getUint32(4, true);
	if (view.getUint16(0, true) !== 0x0200 || size < 8 || size > data.length || mask & ~0xf7) return undefined;
	const state: TextState = {};
	let at = 8;
	let length = 0;
	for (const [name, bit, bytes] of FIELDS) {
		if (!((mask >> bit) & 1)) continue;
		at = Math.ceil(at / bytes) * bytes;
		if (at + bytes > size) return undefined;
		const value = bytes === 4 ? view.getUint32(at, true) : bytes === 2 ? view.getUint16(at, true) : data[at]!;
		at += bytes;
		if (name === 'name') length = value;
		else state[name] = value;
	}
	if (mask & 1) {
		at = Math.ceil(at / 4) * 4;
		const wide = length < COMPRESSED;
		const count = length % COMPRESSED;
		if (count > size - at) return undefined;
		let text = '';
		for (let i = 0; i + (wide ? 1 : 0) < count; i += wide ? 2 : 1) text += String.fromCharCode(wide ? view.getUint16(at + i, true) : data[at + i]!);
		state.name = text;
	}
	return { state, size };
}
export function writeText(state: TextState): Uint8Array {
	const body = new ByteWriter();
	const text = new ByteWriter();
	let mask = 0;
	for (const [name, bit, bytes] of FIELDS) {
		const value = state[name];
		if (value === undefined) continue;
		mask |= 1 << bit;
		while (body.size % bytes) body.u8(0);
		if (typeof value === 'string') {
			const wide = /[^\u0000-\u00ff]/u.test(value);
			if (wide) text.utf16(value);
			else text.bytes(Uint8Array.from(value, (char) => char.charCodeAt(0)));
			body.u32(wide ? text.size : COMPRESSED + text.size);
		} else if (bytes === 4) body.u32(value);
		else if (bytes === 2) body.u16(value);
		else body.u8(value);
	}
	while (body.size % 4) body.u8(0);
	while (text.size % 4) text.u8(0);
	return new ByteWriter().u16(0x0200).u16(4 + body.size + text.size).u32(mask).bytes(body.toBytes()).bytes(text.toBytes()).toBytes();
}

export function fontOf({ name, height = DEFAULT_HEIGHT, effects = 0, weight = 400 }: TextState): PptControlFont {
	const has = (bit: number): boolean => (effects & bit) !== 0;
	return Object.freeze({
		...(name ? { name } : {}),
		size: height / 20,
		bold: has(EFFECTS.bold) || weight >= 700,
		italic: has(EFFECTS.italic),
		underline: has(EFFECTS.underline),
		strikethrough: has(EFFECTS.strikethrough),
	});
}
export const alignOf = ({ align }: TextState): PptControlTextAlign => (align === ALIGN.right ? 'right' : align === ALIGN.center ? 'center' : 'left');

/** Change the font; null gives back the usual one. */
export function changeFont(state: TextState, change: Partial<PptControlFont> | null): TextState {
	if (change === null) return state.align === undefined ? {} : { align: state.align };
	if (typeof change !== 'object') refuse('Control font must be an object or null');
	const next = { ...state };
	const { name, size } = change;
	if (name !== undefined) {
		if (typeof name !== 'string' || !name || name.length > 31 || /[\0-\x1f]/.test(name)) refuse('Control font name must be 1 to 31 characters without control characters');
		if (name !== next.name) delete next.charset;
		next.name = name;
	}
	if (size !== undefined) {
		if (typeof size !== 'number' || !(size >= 1 && size <= 1638)) refuse('Control font size must lie between 1 and 1638 points');
		next.height = Math.round(size * 20);
	}
	for (const [effect, bit] of Object.entries(EFFECTS)) {
		const on = change[effect as keyof typeof EFFECTS];
		if (on === undefined) continue;
		if (typeof on !== 'boolean') refuse(`Control font ${effect} must be true or false`);
		next.effects = ((on ? (next.effects ?? 0) | bit : (next.effects ?? 0) & ~bit) | AUTO_COLOR) >>> 0;
		if (effect === 'bold') next.weight = on ? 700 : 400;
	}
	return next;
}
export const changeAlign = (state: TextState, align: unknown): TextState =>
	typeof align === 'string' && Object.hasOwn(ALIGN, align) ? { ...state, align: ALIGN[align as PptControlTextAlign] } : refuse('Control textAlign must be left, center or right');
