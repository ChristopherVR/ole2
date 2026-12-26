/**
 * Drawings of Excel 3 and 4 in the layout of Excel 5.0, which has the same fields with room
 * for a name, and some more for texts and pictures.
 *
 * @module legacy-excel-old-objects
 */
import { ByteWriter } from './legacy-excel-stream-model.js';

/** Bytes of a drawing between the common fields and the macro, by type. */
const BODIES: Readonly<Record<number, number>> = {
	0: 22, // group
	1: 8, // line
	2: 10, // rectangle
	3: 10, // oval
	4: 10, // arc
	5: 28, // chart
	6: 32, // text
	7: 32, // button
	8: 22, // picture
	9: 32, // polygon
};
const COMMON = 30;
const RUN = 8;

/** An `OBJ` record of Excel 5.0, or undefined for a drawing that is damaged or unknown. */
export function convertOldObject(
	data: Uint8Array,
	font: (index: number) => number,
): { data: Uint8Array; macro?: Uint8Array } | undefined {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	if (data.length < COMMON) return undefined;
	const type = view.getUint16(4, true);
	const size = BODIES[type];
	if (size === undefined || data.length < COMMON + size) return undefined;
	const macro = view.getUint16(26, true);
	const body = data.subarray(COMMON, COMMON + size);
	// The size of a macro does not count the byte that makes it even.
	const from = COMMON + size;
	let at = from + macro + (macro & 1);
	const out = new ByteWriter().bytes(data.subarray(0, 26)).u32(0).u32(0).bytes(body);
	if (type === 8) out.u32(0);
	if (type === 6 || type === 7) {
		const fields = COMMON + 10;
		const [length, runs] = [view.getUint16(fields, true), view.getUint16(fields + 4, true)];
		const text = length + (length & 1);
		if (at + length > data.length || runs % RUN) return undefined;
		out.u32(0).bytes(data.subarray(at, at + length));
		if (length & 1) out.u8(0);
		at += text;
		if (at + runs > data.length) return undefined;
		for (let i = 0; i < runs; i += RUN)
			out.u16(view.getUint16(at + i, true)).u16(font(view.getUint16(at + i + 2, true))).u32(0);
	}
	// A text with its length before it.
	const text = data.subarray(from + 1, from + macro);
	return { data: out.done(), ...(macro ? { macro: text.length === data[from] ? text : new Uint8Array() } : {}) };
}
