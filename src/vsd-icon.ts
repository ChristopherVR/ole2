/** Pictures of 32 by 32 points that stand for a master in a stencil. */
import { VsdError } from './vsd-reader.js';
import { joinBytes } from './vsd-records.js';

const SIZE = 32;
const LONGEST = 0x7f;
const WHITE = 15;

/** Runs of the same byte as `0x80 | count, byte`, and everything else as `count, bytes`. */
function pack(data: Uint8Array): Uint8Array {
	const parts: Uint8Array[] = [];
	for (let at = 0, plain = 0; at < data.length; ) {
		let end = at + 1;
		while (end < data.length && end - at < LONGEST && data[end] === data[at]) end++;
		const repeated = end - at > 1;
		if (!repeated && end < data.length && end - plain < LONGEST) {
			at = end;
			continue;
		}
		const stop = repeated ? at : end;
		if (stop > plain) parts.push(Uint8Array.of(stop - plain), data.subarray(plain, stop));
		if (repeated) parts.push(Uint8Array.of(0x80 | (end - at), data[at]!));
		at = end;
		plain = end;
	}
	return joinBytes(parts);
}

/** Colour of a point of an icon, counted from its upper left corner: one of the sixteen of Windows
 * (0 black, 1 to 6 dark red, green, yellow, blue, magenta and cyan, 7 light grey, 8 grey, 9 to 14 the
 * bright ones in the same order, 15 white), or undefined where nothing is drawn. */
export type VsdIconColor = (x: number, y: number) => number | undefined;

export function vsdIcon(colorAt: VsdIconColor): Uint8Array {
	const mask = new Uint8Array((SIZE * SIZE) / 8);
	const colors = new Uint8Array((SIZE * SIZE) / 2);
	for (let i = 0; i < SIZE * SIZE; i++) {
		// Rows are stored from the bottom up, as in a bitmap.
		const color = colorAt(i % SIZE, SIZE - 1 - Math.floor(i / SIZE));
		if (color !== undefined && !(Number.isInteger(color) && color >= 0 && color <= WHITE)) throw new VsdError('invalid-master-icon');
		if (color === undefined) mask[i >> 3]! |= 0x80 >> (i & 7);
		colors[i >> 1]! |= (color ?? WHITE) << (i & 1 ? 0 : 4);
	}
	const data = joinBytes([pack(mask), pack(colors)]);
	const head = new Uint8Array(14);
	const view = new DataView(head.buffer);
	view.setUint16(2, SIZE, true);
	view.setUint16(4, SIZE, true);
	view.setUint32(8, data.length, true);
	return joinBytes([head, data]);
}
