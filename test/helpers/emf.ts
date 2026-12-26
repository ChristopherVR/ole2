import { expect } from 'vitest';

export interface Item {
	type: number;
	text?: string;
	/** Where a text starts, in points. */
	at?: [number, number];
	/** A colour of the text or of a brush. */
	rgb?: string;
	points?: [number, number][];
}
/** Records of a metafile; coordinates are points. Also checks its structure. */
export function read(emf: Uint8Array): Item[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	expect([view.getUint32(0, true), view.getUint32(48, true)]).toEqual([1, emf.length]);
	const out: Item[] = [];
	// Logical units are scaled from the window to the size of the picture.
	const window: [number, number] = [0, 0];
	const picture = sizeOf(emf);
	const place = (at: number): [number, number] => [(view.getInt32(at, true) * picture.width) / window[0], (view.getInt32(at + 4, true) * picture.height) / window[1]];
	let at = 0;
	for (; at + 8 <= emf.length; at += view.getUint32(at + 4, true)) {
		const type = view.getUint32(at, true);
		const item: Item = { type };
		if (type === 9) window.splice(0, 2, view.getInt32(at + 8, true), view.getInt32(at + 12, true));
		if (type === 84) {
			const [count, offset] = [view.getUint32(at + 44, true), view.getUint32(at + 48, true)];
			item.at = place(at + 36);
			item.text = Array.from({ length: count }, (_, i) => String.fromCharCode(view.getUint16(at + offset + i * 2, true))).join('');
		}
		if (type === 3 || type === 4)
			item.points = Array.from({ length: view.getUint32(at + 24, true) }, (_, i) => place(at + 28 + i * 8));
		if (type === 24 || type === 39) item.rgb = [0, 1, 2].map((i) => emf[at + (type === 24 ? 8 : 16) + i]!.toString(16).padStart(2, '0')).join('').toUpperCase();
		out.push(item);
	}
	expect(at).toBe(emf.length);
	expect(out.length).toBe(view.getUint32(52, true));
	return out;
}
export const texts = (emf: Uint8Array) => read(emf).flatMap((item) => item.text ?? []);
export const shapes = (emf: Uint8Array, type: 3 | 4) => read(emf).filter((item) => item.type === type).length;
/** Size of a metafile in points. */
export function sizeOf(emf: Uint8Array): { width: number; height: number } {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	return { width: ((view.getInt32(32, true) - view.getInt32(24, true)) / 2540) * 72, height: ((view.getInt32(36, true) - view.getInt32(28, true)) / 2540) * 72 };
}
